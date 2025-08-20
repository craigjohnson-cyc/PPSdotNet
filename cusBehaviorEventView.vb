Imports System.Data.Odbc
Imports System.IO

Public Class cusBehaviorEventView

    Friend EventViewForm As Object
    Private authoray(0, 1)
    Private categoray(0)
    Private discipray(0)
    Private oConnection As New Odbc.OdbcCommand(strconn)
    Private daStuff As New OdbcDataAdapter
    Private dsStuff As New DataSet

    Friend Sub ActionOnEventView_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        EventViewForm = PPSmain.EventView
        authoray(0, 0) = ""
        authoray(0, 1) = 0
        categoray(0) = ""
        discipray(0) = ""
        getconn()
        Dim tq As String = "SELECT DISTINCT RTRIM(staff.llast)+', '+RTRIM(staff.ffirst)+staff.middle as staffname, staff.staff_key from eventlog join staff on eventlog.auth_key=staff.staff_key where eventlog.client_key=" + openclikey.ToString.Trim
        Dim z As Integer = 0
        Try
            oCmd.CommandText = tq
            daStuff.SelectCommand = oCmd
            daStuff.Fill(dsStuff, "staff")
        Catch ex As Exception
            MsgBox("Error: Unable to select staff members from Eventlog table for Client_key = " & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select EventLog")
        End Try
        If dsStuff.Tables("staff").Rows.Count > 0 Then
            ReDim authoray(dsStuff.Tables("staff").Rows.Count - 1, 1)
            Dim StaffRow As DataRow
            For Each StaffRow In dsStuff.Tables("staff").Rows
                authoray(z, 0) = StaffRow("staffname").trim
                authoray(z, 1) = StaffRow("staff_key")
                z = z + 1
            Next
        End If

        tq = "SELECT DISTINCT category from eventlog where eventlog.client_key=" + openclikey.ToString.Trim
        z = 0
        Try
            oCmd.CommandText = tq
            daStuff.SelectCommand = oCmd
            daStuff.Fill(dsStuff, "category")
        Catch ex As Exception
            MsgBox("Error: Unable to select categories from Eventlog table for Client_key = " & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select EventLog")
        End Try
        If dsStuff.Tables("category").Rows.Count > 0 Then
            ReDim categoray(dsStuff.Tables("category").Rows.Count - 1)
            Dim CatRow As DataRow
            For Each CatRow In dsStuff.Tables("category").Rows
                categoray(z) = CatRow("category").trim
                z = z + 1
            Next
        End If

        tq = "SELECT DISTINCT discipline from eventlog where eventlog.client_key=" + openclikey.ToString.Trim
        z = 0
        Try
            oCmd.CommandText = tq
            daStuff.SelectCommand = oCmd
            daStuff.Fill(dsStuff, "discipline")
        Catch ex As Exception
            MsgBox("Error: Unable to select disciplines from Eventlog table for Client_key = " & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select EventLog")
        End Try
        If dsStuff.Tables("discipline").Rows.Count > 0 Then
            ReDim discipray(dsStuff.Tables("discipline").Rows.Count - 1)
            Dim DiscRow As DataRow
            For Each DiscRow In dsStuff.Tables("discipline").Rows
                discipray(z) = DiscRow("discipline").trim
                z = z + 1
            Next
        End If

        With EventViewForm
            '.ComboBox1.DataSource = authoray
            .ComboBox1.DataSource = dsStuff.Tables("staff")
            .ComboBox1.DisplayMember = "staffname"
            .ComboBox1.ValueMember = "staff_key"
            .ComboBox2.DataSource = categoray
            .ComboBox3.DataSource = discipray
            .DateTimePicker1.Value = Now
            .DateTimePicker2.Value = Now
            If Not (EventLogForm.author_checked Or EventLogForm.discipline_checked Or EventLogForm.category_checked Or EventLogForm.date_checked) Then
                .CheckBox1.Checked = False
            End If

            .ComboBox1.Enabled = False
            .ComboBox2.Enabled = False
            .ComboBox3.Enabled = False
            .DateTimePicker1.Enabled = False
            .DateTimePicker2.Enabled = False
        End With 'EventViewForm

    End Sub 'ActionOnEventView_Load

    Friend Sub ActionOnFormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        EventLogForm.viewcancel = False

        With EventViewForm
            If .CheckBox1.CheckState = CheckState.Checked Then
                EventLogForm.date_clause = ""
                EventLogForm.author_clause = ""
                EventLogForm.discipline_clause = ""
                EventLogForm.category_clause = ""
            Else
                If .CheckBox2.CheckState = CheckState.Checked And .ComboBox1.SelectedIndex >= 0 Then
                    EventLogForm.author_clause = "EVENTLOG.AUTH_KEY=" + authoray(.ComboBox1.SelectedIndex, 1).ToString.Trim
                Else
                    EventLogForm.author_clause = ""
                End If
                If .CheckBox3.CheckState = CheckState.Checked And .ComboBox2.SelectedIndex >= 0 Then
                    EventLogForm.category_clause = "EVENTLOG.CATEGORY='" + categoray(.ComboBox2.SelectedIndex).trim + "'"
                Else
                    EventLogForm.category_clause = ""
                End If
                If .CheckBox4.CheckState = CheckState.Checked And .ComboBox3.SelectedIndex >= 0 Then
                    EventLogForm.discipline_clause = "EVENTLOG.DISCIPLINE='" + discipray(.ComboBox3.SelectedIndex).trim + "'"
                Else
                    EventLogForm.discipline_clause = ""
                End If
                If .CheckBox5.CheckState = CheckState.Checked Then
                    EventLogForm.date_clause = "EVENTLOG.NOTEDATE>='" + .DateTimePicker1.Value.ToString.Trim + "'" + " AND EVENTLOG.NOTEDATE<='" + .DateTimePicker2.Value.ToString.Trim + "'"
                Else
                    EventLogForm.date_clause = ""
                End If
                '          Else
                'if ctod(.text2.value)<>{}
                '                  EventLogForm.date_clause = EventLogForm.date_clause + "EVENTLOG.NOTEDATE<='" + .text2.value + "'"
                '              Else
                '                  EventLogForm.date_clause = ""
                '              End If
                '          End If
            End If
        End With 'EventViewForm

        EventViewForm.Close()

    End Sub 'ActionOnFormOK_Click

    Friend Sub ActionOnFormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)


        EventLogForm.viewcancel = True
        EventViewForm.Close()

    End Sub 'SubActionOnFormCancel_Click

    Friend Sub ActionOnCheckBox1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With EventViewForm
            If .CheckBox1.CheckState = CheckState.Checked Then
                .CheckBox2.CheckState = CheckState.Unchecked 'thisform.check2.Value = 0
                .CheckBox3.CheckState = CheckState.Unchecked 'thisform.check3.Value = 0
                .CheckBox4.CheckState = CheckState.Unchecked 'thisform.check4.Value = 0
                .CheckBox5.CheckState = CheckState.Unchecked '.check5.Value = 0
                .ComboBox1.Enabled = False
                .ComboBox2.Enabled = False
                .ComboBox3.Enabled = False
                .DateTimePicker1.Enabled = False
                .DateTimePicker2.Enabled = False
            End If
        End With 'EventViewForm

    End Sub 'ActionOnCheckBox1_CheckedChanged

    Friend Sub ActionOnCheckBox2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With EventViewForm
            If .CheckBox2.CheckState = CheckState.Checked Then
                .CheckBox1.CheckState = CheckState.Unchecked
                .ComboBox1.Enabled = True
            End If
        End With 'EventViewForm

    End Sub 'ActionOnCheckBox2_CheckedChanged

    Friend Sub ActionOnCheckBox3_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With EventViewForm
            If .CheckBox3.CheckState = CheckState.Checked Then
                .CheckBox1.CheckState = CheckState.Unchecked
                .ComboBox2.Enabled = True
            End If
        End With 'EventViewForm

    End Sub 'ActionOnCheckBox3_CheckedChanged

    Friend Sub ActionOnCheckBox4_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With EventViewForm
            If .CheckBox4.CheckState = CheckState.Checked Then
                .CheckBox1.CheckState = CheckState.Unchecked
                .ComboBox3.Enabled = True
            End If
        End With 'EventViewForm

    End Sub 'ActionOnCheckBox4_CheckedChanged

    Friend Sub ActionOnCheckBox5_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With EventViewForm
            If .CheckBox5.CheckState = CheckState.Checked Then
                .CheckBox1.CheckState = CheckState.Unchecked
                .DateTimePicker1.Enabled = True
                .DateTimePicker2.Enabled = True
            End If
        End With 'EventViewForm

    End Sub 'ActionOnCheckBox5_CheckedChanged


End Class
