Imports System
Imports System.Reflection
Imports System.Runtime.InteropServices
Imports System.Data
Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Public Class ToDoList
    ' Data Tables
    Public AllStaffTable As New DataTable
    Public AllAssessTable As New DataTable
    'Data Adapters
    Public daToDoList As New OdbcDataAdapter
    Public daTimeSlips As New OdbcDataAdapter
    'Data Sets
    Public dsToDoList As New DataSet
    Public dsTimeSlips As New DataSet
    'Connections
    Private ToDoListConnection As New OdbcConnection(strconn)
    Private TimeSlipsConnection As New OdbcConnection(strconn)
    'Commands
    Private ToDoListCmd As OdbcCommand
    Private TimeSlipsCmd As OdbcCommand
    'Transactions
    Dim ToDoListTrans As OdbcTransaction
    Dim TimeSlipsTrans As OdbcTransaction
    '
    Public InToDoEdit, InTSEdit, inload, inToDoListedit, just, entire, justthis, clash_told As Boolean
    Public origHeight As Integer
    Public origWidth As Integer
    Public ToDoListTransCommitted, TimeSlipsTransCommitted As Boolean
    Public aBillInfo(0, 5)
    Public UnitTypeRay(0)
    Public notestosigncount As Integer = 0
    Public notestosignray(0, 2)
    Public oneorall As Boolean = False


    Friend WithEvents TabControl1 As System.Windows.Forms.TabControl
    Friend WithEvents TabPage1 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage2 As System.Windows.Forms.TabPage
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents Label11 As System.Windows.Forms.Label
    Friend WithEvents Label10 As System.Windows.Forms.Label
    Friend WithEvents Label9 As System.Windows.Forms.Label
    Friend WithEvents Label8 As System.Windows.Forms.Label
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents objno_Text As System.Windows.Forms.TextBox
    Friend WithEvents Label12 As System.Windows.Forms.Label
    Friend WithEvents title_Text As System.Windows.Forms.TextBox
    Friend WithEvents Label13 As System.Windows.Forms.Label
    Friend WithEvents Mon_Ending As System.Windows.Forms.DateTimePicker
    Friend WithEvents Mon_Begins As System.Windows.Forms.DateTimePicker
    Friend WithEvents Completed As System.Windows.Forms.DateTimePicker
    Friend WithEvents Target As System.Windows.Forms.DateTimePicker
    Friend WithEvents Start As System.Windows.Forms.DateTimePicker
    Friend WithEvents Resp_text As System.Windows.Forms.TextBox
    Friend WithEvents When_text As System.Windows.Forms.TextBox
    Friend WithEvents Spinner1 As System.Windows.Forms.NumericUpDown
    Friend WithEvents Should_text As System.Windows.Forms.TextBox
    Friend WithEvents Pickfly1 As System.Windows.Forms.ComboBox
    Friend WithEvents Combo4 As System.Windows.Forms.ComboBox
    Friend WithEvents Command1 As System.Windows.Forms.Button
    Friend WithEvents instructions_Edit As System.Windows.Forms.TextBox
    Friend WithEvents notes_Edit As System.Windows.Forms.TextBox
    Friend WithEvents Label14 As System.Windows.Forms.Label
    Friend WithEvents DataGrid2 As System.Windows.Forms.DataGrid
    Friend WithEvents Check2 As System.Windows.Forms.CheckBox
    Friend WithEvents Check1 As System.Windows.Forms.CheckBox
    Friend WithEvents TS_Date2 As System.Windows.Forms.DateTimePicker
    Friend WithEvents Label16 As System.Windows.Forms.Label
    Friend WithEvents TS_Date1 As System.Windows.Forms.DateTimePicker
    Friend WithEvents Label15 As System.Windows.Forms.Label
    Friend WithEvents TS_DateRevised As System.Windows.Forms.DateTimePicker
    Friend WithEvents Label17 As System.Windows.Forms.Label
    Friend WithEvents Label18 As System.Windows.Forms.Label
    Friend WithEvents Label19 As System.Windows.Forms.Label
    Friend WithEvents TS_Combo4 As System.Windows.Forms.ComboBox
    Friend WithEvents Units As HTextBox
    Friend WithEvents Label22 As System.Windows.Forms.Label
    Friend WithEvents TimeOut As System.Windows.Forms.DateTimePicker
    Friend WithEvents Label20 As System.Windows.Forms.Label
    Friend WithEvents TimeIn As System.Windows.Forms.DateTimePicker
    Friend WithEvents Label21 As System.Windows.Forms.Label
    Friend WithEvents Combo1 As System.Windows.Forms.ComboBox
    Friend WithEvents GroupBox1 As System.Windows.Forms.GroupBox
    Friend WithEvents Text7 As HTextBox
    Friend WithEvents Label24 As System.Windows.Forms.Label
    Friend WithEvents Text5 As HTextBox
    Friend WithEvents Label28 As System.Windows.Forms.Label
    Friend WithEvents Text1 As HTextBox
    Friend WithEvents Label27 As System.Windows.Forms.Label
    Friend WithEvents Text6 As HTextBox
    Friend WithEvents Label23 As System.Windows.Forms.Label
    Friend WithEvents Modi1 As HTextBox
    Friend WithEvents modi_label As System.Windows.Forms.Label
    Friend WithEvents Text8 As HTextBox
    Friend WithEvents Label25 As System.Windows.Forms.Label
    Friend WithEvents TimeSlipNotes As HTextBox
    Friend WithEvents Label29 As System.Windows.Forms.Label
    Friend WithEvents g2Edit As System.Windows.Forms.Button
    Friend WithEvents g2Insert As System.Windows.Forms.Button
    Friend WithEvents g2Cancel As System.Windows.Forms.Button
    Friend WithEvents g1Cancel As System.Windows.Forms.Button
    Friend WithEvents g1OK As System.Windows.Forms.Button
    Friend WithEvents g1Edit As System.Windows.Forms.Button
    Friend WithEvents g2OK As System.Windows.Forms.Button
    Friend WithEvents g2Delete As System.Windows.Forms.Button
    Public DeferredUpdateCount As Integer = -1
    Private Sub ToDoList_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        Me.Visible = False
        inload = True
        DeferredUpdateCount = -1
        ToDoListTransCommitted = True
        TimeSlipsTransCommitted = True
        InToDoEdit = False
        InTSEdit = False
        ToDoForm = Me
        origHeight = Me.Height
        origWidth = Me.Width
        Me.origHeight = Me.ClientSize.Height
        Me.origWidth = Me.ClientSize.Width
        Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
        Width = PPSMainForm.ClientRectangle.Width
        Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
        Left = 0
        ResizeMe2(Me)
        Me.Visible = True
        LoadRays()
        Dim formcap As String = ""
        formcap = "ToDo List for "
        Me.Text = formcap + userfirst.Trim + " " + userlast.Trim
        rebuildallassess()  'do rebuildallassess in pps
        ' Set up Assessment listbox list items
        AllAssessTable.Columns.Add("AssessName")
        AllAssessTable.Columns.Add("AssessKey")
        Dim r As Integer
        For r = 0 To allAssess.GetUpperBound(0)
            AllAssessTable.Rows.Add(New Object() {allAssess(r).Assessment, allAssess(r).AssessKey})
        Next
        Me.Combo4.DataSource = AllAssessTable
        Me.Combo4.DisplayMember = "AssessName"
        Me.Combo4.ValueMember = "AssessKey"

        AllStaffTable.Columns.Add("StaffName")
        AllStaffTable.Columns.Add("StaffKey")
        For r = 0 To allStaff.GetUpperBound(0)
            AllStaffTable.Rows.Add(New Object() {allStaff(r).StaffName, allStaff(r).StaffKey})
        Next
        Me.Pickfly1.DataSource = AllStaffTable
        Me.Pickfly1.DisplayMember = "StaffName"
        Me.Pickfly1.ValueMember = "StaffKey"

        LoadToDoList()
        LoadTimeSlips()

        Me.DataGrid1.DataSource = dsToDoList
        Me.DataGrid1.DataMember = "todolist"

        Me.DataGrid2.DataSource = dsTimeSlips
        Me.DataGrid2.DataMember = "timeslips"

        'Set up datagrid 1
        Me.g1Edit.Visible = True
        Me.g1OK.Visible = False
        Me.g1Cancel.Visible = False
        '  0. objno,
        '  1. title,
        '  2. rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull,
        '  3. startdate,
        '  4. target,
        '  5. completed,
        '  6. mon_begins,
        '  7. mon_ending,
        '  8. objective,
        '  9. cyclemon,
        ' 10. cycleday,
        ' 11. notes,
        ' 12. servobj.client_key,
        ' 13. servobj.resp_key,
        ' 14. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,
        ' 15. daycomp,
        ' 16. discipline, 
        ' 17. plan_key,
        ' 18. completed as wascomp,
        ' 19. assessment_key,
        ' 20. asmdone_key,
        ' 21. usetimeslips,
        ' 22. objsignoff,
        ' 23. signature,
        ' 24. signoffdate,
        ' 25. so_state,
        ' 26. executed,
        ' 27. in_review,
        ' 28. enroll_key,
        ' 29. servobj_key
        Dim ts1 As New DataGridTableStyle
        ts1.PreferredRowHeight = 30
        ts1.MappingName = "todolist"
        Dim myDataCol3 As New DataGridTextBoxColumn
        With ts1.GridColumnStyles
            ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
            With .Item(0)
                .HeaderText = "Obj. #"
                .MappingName = "objno"
                .Width = 0.1 * Me.DataGrid1.Width '50 'Me.DataGrid1.Width
                .NullText = String.Empty
            End With
            ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
            With .Item(1)
                .HeaderText = "Objective Title"
                .MappingName = "title"
                .Width = 0.6 * Me.DataGrid1.Width '300 'Me.DataGrid1.Width
                .NullText = String.Empty
            End With
            ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
            '        me.pAGEFRAME1.page1.label14.caption = refertocli
            With .Item(2)
                .MappingName = refertocli
                .HeaderText = "clifull"
                .Width = 0.25 * Me.DataGrid1.Width '120
                .NullText = String.Empty
            End With
            ts1.GridColumnStyles.Add(myDataCol3)
            DataGrid1.TableStyles.Add(ts1)
        End With

        Me.DataGrid1.CaptionVisible = False
        Me.g1Edit.Left = Me.DataGrid1.Left
        Me.g1Edit.Width = Me.DataGrid1.Width
        Me.g1OK.Width = Me.DataGrid1.Width * 0.5
        Me.g1Cancel.Width = Me.g1OK.Width
        Me.g1OK.Left = Me.DataGrid1.Left
        Me.g1Cancel.Left = Me.g1OK.Left + Me.g1OK.Width

        Me.DataGrid1.ReadOnly = True
        Me.DataGrid1.AllowNavigation = True
        Me.DataGrid1.Enabled = True
        'DataBindings
        Me.objno_Text.DataBindings.Add("Text", dsToDoList, "todolist.objno")
        Me.title_Text.DataBindings.Add("Text", dsToDoList, "todolist.title")
        Me.Start.DataBindings.Add("Value", dsToDoList, "todolist.startdate")
        Me.Target.DataBindings.Add("Value", dsToDoList, "todolist.target")
        Me.Completed.DataBindings.Add("Value", dsToDoList, "todolist.completed")
        Me.Mon_Begins.DataBindings.Add("Value", dsToDoList, "todolist.mon_begins")
        Me.Mon_Ending.DataBindings.Add("Value", dsToDoList, "todolist.mon_ending")
        'Me.Resp_text.DataBindings.Add("Text", dsToDoList, "todolist.resp_key")
        Me.notes_Edit.DataBindings.Add("Text", dsToDoList, "todolist.notes")
        Me.instructions_Edit.DataBindings.Add("Text", dsToDoList, "todolist.objective")
        '.resp_Text.controlsource = "me.pAGEFRAME1.page1.gsel1.dataray[max(1,me.pAGEFRAME1.page1.gsel1.list.listindex),15]"
        '.pickfly1.controlsource = "me.pAGEFRAME1.page1.gsel1.dataray[max(1,me.pAGEFRAME1.page1.gsel1.list.listindex),17]"
        cycleme()

        '  0. actiondate, 
        '  1. ts_status,
        '  2. t_timein, 
        '  3. t_timeout, 
        '  4. units, 
        '  5. notes, 
        '  6. signature, 
        '  7. coversthru, 
        '  8. signoffdate, 
        '  9. servobj_key, 
        ' 10. writer,
        ' 11. resp_key,
        ' 12. date_range,
        ' 13. revisiondate,
        ' 14. bilprocedu, 
        ' 15. bilproduct, 
        ' 16. bilunitcost, 
        ' 17. bilunitmsur, 
        ' 18. bilprovr_key, 
        ' 19. bilcomments,
        ' 20. enroll_key,
        ' 21. bilexpdate,
        ' 22. bilprocmodi,
        ' 23. bilprockey,
        ' 24. timeslip_key , 

        'Set up TimeSlips datagrid
        Dim myDataCol10 As New DataGridTextBoxColumn
        Dim myDataCol11 As New DataGridTextBoxColumn
        Dim myDataCol12 As New DataGridTextBoxColumn
        Dim ts2 As New DataGridTableStyle
        ts2.PreferredRowHeight = 30
        ts2.MappingName = "timeslips"
        With ts2.GridColumnStyles
            ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
            With .Item(0)
                .HeaderText = "Time Slip Date"
                .MappingName = "actiondate"
                .Width = 0.2 * Me.DataGrid2.Width '50 'Me.DataGrid1.Width
                .NullText = String.Empty
            End With
            ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
            With .Item(1)
                .HeaderText = "Time Slip Status"
                .MappingName = "ts_status"
                .Width = 0.75 * Me.DataGrid2.Width '50 'Me.DataGrid1.Width
                .NullText = String.Empty
            End With
        End With
        ts1.GridColumnStyles.Add(myDataCol3)
        DataGrid2.TableStyles.Add(ts2)
        Me.DataGrid2.CaptionVisible = True

        Me.g2Insert.Width = Me.DataGrid2.Width * 0.33
        Me.g2Edit.Left = Me.g2Insert.Left + Me.g2Insert.Width
        Me.g2Edit.Width = Me.DataGrid2.Width * 0.33
        Me.g2Delete.Width = Me.DataGrid2.Width * 0.33
        Me.g2Delete.Left = Me.g2Edit.Left + Me.g2Edit.Width
        Me.g2OK.Width = Me.DataGrid2.Width * 0.5
        Me.g2Cancel.Width = Me.g2OK.Width
        Me.g2OK.Left = Me.DataGrid2.Left
        Me.g2Cancel.Left = Me.g2OK.Left + Me.g2OK.Width

        Me.g2Insert.Enabled = permitted("TODOLISTTIMESLIP", "INSERT")
        Me.g2Edit.Enabled = permitted("TODOLISTTIMESLIP", "UPDATE")
        Me.g2Delete.Enabled = permitted("TODOLISTTIMESLIP", "DELETE")
        Me.g2Insert.Visible = True
        Me.g2Edit.Visible = True
        Me.g2Delete.Visible = True
        Me.g2OK.Visible = False
        Me.g2Cancel.Visible = False

        Me.Visible = True
        MyBase.btnSpellChkr.Enabled = False

        Me.GroupBox1.Visible = False
        Me.TS_Combo4.Visible = False
        Me.Text5.Visible = False
        Me.Text7.Visible = False
        Me.Text8.Visible = False
        Me.Modi1.Visible = False
        Me.Text6.Visible = False
        Me.instructions_Edit.ReadOnly = True
        Me.instructions_Edit.BackColor = DisabledBackColor
        Me.instructions_Edit.ForeColor = DisabledForeColor
        Me.notes_Edit.ReadOnly = True
        Me.notes_Edit.BackColor = DisabledBackColor
        Me.notes_Edit.ForeColor = DisabledForeColor
        Me.TimeSlipNotes.ReadOnly = True
        Me.TimeSlipNotes.BackColor = DisabledBackColor
        Me.TimeSlipNotes.ForeColor = DisabledForeColor
        Me.TS_Date1.DataBindings.Add("Value", dsToDoList, "timeslips.actiondate") '  0. actiondate, 
        '  1. ts_status,
        Me.TimeIn.DataBindings.Add("Value", dsToDoList, "timeslips.t_timein") '  2. t_timein, 
        Me.TimeOut.DataBindings.Add("Value", dsToDoList, "timeslips.t_timeout") '  3. t_timeout, 
        Me.Units.DataBindings.Add("Text", dsToDoList, "timeslips.units") '  4. units, 
        Me.TimeSlipNotes.DataBindings.Add("Text", dsToDoList, "timeslips.notes") '  5. notes, 
        '  6. signature, 
        Me.TS_Date2.DataBindings.Add("Value", dsToDoList, "timeslips.coversthru") '  7. coversthru, 
        '  8. signoffdate, 
        '  9. servobj_key, 
        ' 10. writer,
        ' 11. resp_key,
        ' 12. date_range,
        Me.TS_DateRevised.DataBindings.Add("Value", dsToDoList, "timeslips.revisiondate") ' 13. revisiondate,
        Me.Text7.DataBindings.Add("Text", dsToDoList, "timeslips.bilprocedu") ' 14. bilprocedu, 
        Me.Text8.DataBindings.Add("Text", dsToDoList, "timeslips.bilproduct") ' 15. bilproduct, 
        Me.Text6.DataBindings.Add("Text", dsToDoList, "timeslips.bilunitcost") ' 16. bilunitcost, 
        'Me.TS_Date1.DataBindings.Add("Value", dsToDoList, "timeslips.bilunitmsur") ' 17. bilunitmsur, 
        ' 18. bilprovr_key, 
        ' 19. bilcomments,
        ' 20. enroll_key,
        ' 21. bilexpdate,
        Me.Modi1.DataBindings.Add("Text", dsToDoList, "timeslips.bilprocmodi") ' 22. bilprocmodi,
        ' 23. bilprockey,
        ' 24. timeslip_key , 

        If dsToDoList.Tables(0).Rows.Count > 0 AndAlso dsToDoList.Tables(0).Rows(0)(21) = 1 Then 'me.pageframe1.page1.gsel1.dataray[max(1,me.pAGEFRAME1.page1.gsel1.list.ListIndex),22]=true then
            Me.Label4.Text = "Timeslips should be done"
        Else
            Me.Label4.Text = "Notes should be done"
        End If
    End Sub
    Private Sub LoadToDoList()
        '  0. objno,
        '  1. title,
        '  2. rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull,
        '  3. startdate,
        '  4. target,
        '  5. completed,
        '  6. mon_begins,
        '  7. mon_ending,
        '  8. objective,
        '  9. cyclemon,
        ' 10. cycleday,
        ' 11. notes,
        ' 12. servobj.client_key,
        ' 13. servobj.resp_key,
        ' 14. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,
        ' 15. daycomp,
        ' 16. discipline, 
        ' 17. plan_key,
        ' 18. completed as wascomp,
        ' 19. assessment_key,
        ' 20. asmdone_key,
        ' 21. usetimeslips,
        ' 22. objsignoff,
        ' 23. signature,
        ' 24. signoffdate,
        ' 25. so_state,
        ' 26. executed,
        ' 27. in_review,
        ' 28. enroll_key,
        ' 29. servobj_key
        If ToDoListTransCommitted Then
            GetToDoListConnection()
            ToDoListTrans = ToDoListConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
            ToDoListCmd.Transaction = ToDoListTrans
            ToDoListTransCommitted = False
        End If
        Dim tq As String
        If permitted("SERVOBJ", "SELECT") Then
            If svonebrow = "staffonly" Then
                'tq = "Select objno, title, rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull, "
                'tq = tq + "case when startdate='01/01/1900' then '' else convert(char(10),startdate,101) end as startdate, "
                'tq = tq + "case when target='01/01/1900' then '' else convert(char(10),target,101) end as target, "
                'tq = tq + "case when completed='01/01/1900' then '' else convert(char(10),completed,101) end as completed, "
                'tq = tq + "case when mon_begins='01/01/1900' then '' else convert(char(10),mon_begins,101) end as mon_begins, "
                'tq = tq + "case when mon_ending='01/01/1900' then '' else convert(char(10),mon_ending,101) end as mon_ending, "
                'tq = tq + "objective, cyclemon, cycleday, notes, servobj.client_key, servobj.resp_key, rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+"
                'tq = tq + "staff.middle as resfull, daycomp, discipline, plan_key, "
                'tq = tq + "case when completed='01/01/1900' then '' else convert(char(10),completed,101) end as wascomp, "
                'tq = tq + "assessment_key, asmdone_key,usetimeslips, objsignoff, signature, "
                'tq = tq + "case when signoffdate='01/01/1900' then '' else convert(char(10),signoffdate,101) end as signoffdate, "
                'tq = tq + "so_state,executed, in_review, enroll_key, servobj_key from servobj left outer join staff on servobj.resp_key="
                'tq = tq + "staff.staff_key left outer join clients on clients.client_key=servobj.client_key where servobj.resp_key=" + userstafky.ToString.Trim + " and "
                'tq = tq + "(  target<getdate() or "
                'tq = tq + "( startdate<getdate() and ISNULL((SELECT MAX(COVERSTHRU) FROM TODOLISTTIMESLIP WHERE TODOLISTTIMESLIP.SERVOBJ_KEY=SERVOBJ.SERVOBJ_KEY),CAST('01/01/1900' AS DATETIME))<DATEADD(m,-cyclemon,DATEADD(d,-cycleday,GETDATE())) AND "
                'tq = tq + "mon_ending='1/1/1900') or ( mon_BEGINS<getdate() and usetimeslips=1 and ISNULL((SELECT MAX(COVERSTHRU) FROM TODOLISTTIMESLIP WHERE TODOLISTTIMESLIP.SERVOBJ_KEY=SERVOBJ.SERVOBJ_KEY),CAST('01/01/1900' AS DATETIME))<DATEADD(m,-cyclemon"
                'tq = tq + ",DATEADD(d,-cycleday,GETDATE())) AND mon_ending<>'1/1/1900'))"
                tq = "Select objno, title, rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull, "
                tq = tq + "startdate, target, completed, mon_begins, mon_ending, objective, cyclemon, cycleday, notes, servobj.client_key, servobj.resp_key, rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+"
                tq = tq + "staff.middle as resfull, daycomp, discipline, plan_key, completed as wascomp, assessment_key, asmdone_key,usetimeslips, objsignoff, signature, signoffdate, "
                tq = tq + "so_state,executed, in_review, enroll_key, servobj_key from servobj left outer join staff on servobj.resp_key="
                tq = tq + "staff.staff_key left outer join clients on clients.client_key=servobj.client_key where servobj.resp_key=" + userstafky.ToString.Trim + " and "
                tq = tq + "(  target<getdate() or "
                tq = tq + "( startdate<getdate() and ISNULL((SELECT MAX(COVERSTHRU) FROM TODOLISTTIMESLIP WHERE TODOLISTTIMESLIP.SERVOBJ_KEY=SERVOBJ.SERVOBJ_KEY),CAST('01/01/1900' AS DATETIME))<DATEADD(m,-cyclemon,DATEADD(d,-cycleday,GETDATE())) AND "
                tq = tq + "mon_ending='1/1/1900') or ( mon_BEGINS<getdate() and usetimeslips=1 and ISNULL((SELECT MAX(COVERSTHRU) FROM TODOLISTTIMESLIP WHERE TODOLISTTIMESLIP.SERVOBJ_KEY=SERVOBJ.SERVOBJ_KEY),CAST('01/01/1900' AS DATETIME))<DATEADD(m,-cyclemon"
                tq = tq + ",DATEADD(d,-cycleday,GETDATE())) AND mon_ending<>'1/1/1900'))"
                'Only for open folder
                oneorall = True
            Else
                ' For all clients
                'tq = "select objno, title, rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull, "
                'tq = tq + "case when startdate='01/01/1900' then '' else convert(char(10),startdate,101) end as startdate, "
                'tq = tq + "case when target='01/01/1900' then '' else convert(char(10),target,101) end as target, "
                'tq = tq + "case when completed='01/01/1900' then '' else convert(char(10),completed,101) end as completed, "
                'tq = tq + "case when mon_begins='01/01/1900' then '' else convert(char(10),mon_begins,101) end as mon_begins, "
                'tq = tq + "case when mon_ending='01/01/1900' then '' else convert(char(10),mon_ending,101) end as mon_ending, "
                'tq = tq + "objective, cyclemon, cycleday, notes, servobj.client_key, servobj.resp_key, rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+"
                'tq = tq + "staff.middle as resfull, daycomp, discipline, plan_key, "
                'tq = tq + "case when completed='01/01/1900' then '' else convert(char(10),completed,101) end as wascomp, "
                'tq = tq + "assessment_key, asmdone_key,usetimeslips, objsignoff, signature, "
                'tq = tq + "case when signoffdate='01/01/1900' then '' else convert(char(10),signoffdate,101) end as signoffdate, "
                'tq = tq + "so_state, executed, in_review,enroll_key,servobj_key from servobj left outer join staff on servobj.resp_key="
                'tq = tq + "staff.staff_key left outer join clients on servobj.client_key=clients.client_key where "
                'tq = tq + "servobj.client_key=" + openclikey.ToString.Trim + " and servobj.resp_key=" + userstafky.ToString.Trim + " and completed='01/01/1900' and "
                'tq = tq + "(  target<getdate() or "
                'tq = tq + "( startdate<getdate() and ISNULL((SELECT MAX(COVERSTHRU) FROM TODOLISTTIMESLIP WHERE TODOLISTTIMESLIP.SERVOBJ_KEY=SERVOBJ.SERVOBJ_KEY),CAST('01/01/1900' AS DATETIME))<DATEADD(m,-cyclemon,DATEADD(d,-cycleday,GETDATE())) AND "
                'tq = tq + "mon_ending='1/1/1900') or ( mon_BEGINS<getdate() and usetimeslips=1 and ISNULL((SELECT MAX(COVERSTHRU) FROM TODOLISTTIMESLIP WHERE TODOLISTTIMESLIP.SERVOBJ_KEY=SERVOBJ.SERVOBJ_KEY),CAST('01/01/1900' AS DATETIME))<DATEADD(m,-cyclemon"
                'tq = tq + ",DATEADD(d,-cycleday,GETDATE())) AND mon_ending<>'1/1/1900'))"
                tq = "select objno, title, rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull, startdate, target, completed, mon_begins, mon_ending, "
                tq = tq + "objective, cyclemon, cycleday, notes, servobj.client_key, servobj.resp_key, rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+"
                tq = tq + "staff.middle as resfull, daycomp, discipline, plan_key, completed wascomp, assessment_key, asmdone_key,usetimeslips, objsignoff, signature, signoffdate, "
                tq = tq + "so_state, executed, in_review,enroll_key,servobj_key from servobj left outer join staff on servobj.resp_key="
                tq = tq + "staff.staff_key left outer join clients on servobj.client_key=clients.client_key where "
                tq = tq + "servobj.client_key=" + openclikey.ToString.Trim + " and servobj.resp_key=" + userstafky.ToString.Trim + " and completed='01/01/1900' and "
                tq = tq + "(  target<getdate() or "
                tq = tq + "( startdate<getdate() and ISNULL((SELECT MAX(COVERSTHRU) FROM TODOLISTTIMESLIP WHERE TODOLISTTIMESLIP.SERVOBJ_KEY=SERVOBJ.SERVOBJ_KEY),CAST('01/01/1900' AS DATETIME))<DATEADD(m,-cyclemon,DATEADD(d,-cycleday,GETDATE())) AND "
                tq = tq + "mon_ending='1/1/1900') or ( mon_BEGINS<getdate() and usetimeslips=1 and ISNULL((SELECT MAX(COVERSTHRU) FROM TODOLISTTIMESLIP WHERE TODOLISTTIMESLIP.SERVOBJ_KEY=SERVOBJ.SERVOBJ_KEY),CAST('01/01/1900' AS DATETIME))<DATEADD(m,-cyclemon"
                tq = tq + ",DATEADD(d,-cycleday,GETDATE())) AND mon_ending<>'1/1/1900'))"
                oneorall = False
            End If
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daToDoList)
            Try
                ToDoListCmd.CommandText = tq
                daToDoList.SelectCommand = ToDoListCmd
                daToDoList.Fill(dsToDoList, "todolist")
            Catch ex As Exception
                MsgBox("Error: Unable to access SERVOBJ table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select ServObj")
            End Try
            Try
                ToDoListCmd.CommandText = tq
                daToDoList.SelectCommand = ToDoListCmd
                daToDoList.Fill(dsToDoList, "todolist")
                daToDoList.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception

            End Try
            Try
                daToDoList.UpdateCommand = cb.GetUpdateCommand()
            Catch ex2 As Exception
                '.dontpostcol[11]=false
                '.dontpostcol[19]=false
                '.dontpostcol[20]=false
                tq = "UPDATE SERVOBJ SET NOTES = ?,ASSESSMENT_KEY = ?,ASMDONE_KEY = ?,SIGNATURE = ?,SIGNOFFDATE = ?,SO_STATE = ? WHERE SERVOBJ_KEY = ?"
                daToDoList.UpdateCommand = New OdbcCommand(tq, ToDoListConnection)
                '.dontpostcol[11]=false
                '.dontpostcol[19]=false
                '.dontpostcol[20]=false


                ' 11. NOTES,
                daToDoList.UpdateCommand.Parameters.Add("@NOTES", OdbcType.Text)
                daToDoList.UpdateCommand.Parameters(0).SourceColumn = "NOTES"
                ' 19. ASSESSMENT_KEY,
                daToDoList.UpdateCommand.Parameters.Add("@ASSESSMENT_KEY", OdbcType.Int)
                daToDoList.UpdateCommand.Parameters(1).SourceColumn = "ASSESSMENT_KEY"
                ' 20. ASMDONE_KEY,
                daToDoList.UpdateCommand.Parameters.Add("@ASMDONE_KEY", OdbcType.Int)
                daToDoList.UpdateCommand.Parameters(2).SourceColumn = "ASMDONE_KEY"
                ' 23. SIGNATURE,
                daToDoList.UpdateCommand.Parameters.Add("@SIGNATURE", OdbcType.Text)
                daToDoList.UpdateCommand.Parameters(3).SourceColumn = "SIGNATURE"
                ' 24. SIGNOFFDATE,
                daToDoList.UpdateCommand.Parameters.Add("@SIGNOFFDATE", OdbcType.SmallDateTime)
                daToDoList.UpdateCommand.Parameters(4).SourceColumn = "SIGNOFFDATE"
                ' 25. SO_STATE,
                daToDoList.UpdateCommand.Parameters.Add("@SO_STATE", OdbcType.Char)
                daToDoList.UpdateCommand.Parameters(5).SourceColumn = "SO_STATE"
                ' 29.	SERVOBJ_KEY
                daToDoList.UpdateCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                daToDoList.UpdateCommand.Parameters(6).SourceColumn = "SERVOBJ_KEY"
                daToDoList.UpdateCommand.Transaction = daToDoList.InsertCommand.Transaction
            End Try
            'Try
            '    daToDoList.DeleteCommand = cb.GetDeleteCommand
            'Catch ex2 As Exception
            '    daToDoList.DeleteCommand = New OdbcCommand("DELETE ToDoListULE WHERE ToDoList_KEY = ?", ToDoListConnection)
            '    daToDoList.DeleteCommand.Parameters.Add("@ToDoList_KEY", OdbcType.Int)
            '    daToDoList.DeleteCommand.Parameters(0).Value = "ToDoList_KEY"
            '    daToDoList.DeleteCommand.Transaction = daToDoList.InsertCommand.Transaction
            'End Try
            'Else
            '    Me.TabPage4.Enabled = False
        End If
        Dim k As Integer
        For k = 0 To dsToDoList.Tables("todolist").Rows.Count - 1
            If dsToDoList.Tables("todolist").Rows(k)(0).trim = Nothing Then 'Or dsToDoList.Tables("ToDoList").Rows(k)(0) = DBNull Then 'isnull(trim(this.dataray[k,1]))
                dsToDoList.Tables("todolist").Rows(k)(0) = ""
            End If
        Next
        If dsToDoList.Tables("todolist").Rows.Count = 0 Then
            Me.Spinner1.Value = 0
        End If
    End Sub
    Private Sub LoadTimeSlips()
        If TimeSlipsTransCommitted Then
            GetTimeSlipsConnection()
            TimeSlipsTrans = TimeSlipsConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
            TimeSlipsCmd.Transaction = TimeSlipsTrans
            TimeSlipsTransCommitted = False
        End If

        Dim tq As String
        Dim todolistrow As Integer = 0
        If Me.DataGrid1.CurrentRowIndex >= 0 Then
            todolistrow = Me.DataGrid1.CurrentRowIndex
        End If
        If dsToDoList.Tables(0).Rows.Count > 0 AndAlso dsToDoList.Tables(0).Rows(0)(21) = 1 Then
            'If dsToDoList.Tables(0).Rows(0)(21) = 1 Then
            tq = "Select actiondate,ts_status, t_timein, t_timeout, units, notes, signature, coversthru, signoffdate, servobj_key, rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as writer, resp_key, date_range,revisiondate, bilprocedu, bilproduct, "
            tq = tq + "bilunitcost, bilunitmsur, bilprovr_key, bilcomments, enroll_key, bilexpdate, bilprocmodi, bilprockey,timeslip_key from todolisttimeslip join staff on staff_key=resp_key where servobj_key=" + dsToDoList.Tables(0).Rows(todolistrow)(29).ToString.Trim
            tq = tq + " order by coversthru desc"
        Else
            tq = "Select actiondate,ts_status, t_timein, t_timeout, units, notes, signature, coversthru, signoffdate, servobj_key, rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as writer, resp_key, date_range,revisiondate, bilprocedu, bilproduct, "
            tq = tq + "bilunitcost, bilunitmsur, bilprovr_key, bilcomments, enroll_key, bilexpdate, bilprocmodi, bilprockey,timeslip_key from todolisttimeslip join staff on staff_key=resp_key where servobj_key=-9"
            tq = tq + " order by coversthru desc"
            'End If
        End If

        '  0. actiondate, 
        '  1. ts_status,
        '  2. t_timein, 
        '  3. t_timeout, 
        '  4. units, 
        '  5. notes, 
        '  6. signature, 
        '  7. coversthru, 
        '  8. signoffdate, 
        '  9. servobj_key, 
        ' 10. writer,
        ' 11. resp_key,
        ' 12. date_range,
        ' 13. revisiondate,
        ' 14. bilprocedu, 
        ' 15. bilproduct, 
        ' 16. bilunitcost, 
        ' 17. bilunitmsur, 
        ' 18. bilprovr_key, 
        ' 19. bilcomments,
        ' 20. enroll_key,
        ' 21. bilexpdate,
        ' 22. bilprocmodi,
        ' 23. bilprockey,
        ' 24. timeslip_key , 
        Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daTimeSlips)
        Try
            TimeSlipsCmd.CommandText = tq
            daTimeSlips.SelectCommand = TimeSlipsCmd
            daTimeSlips.Fill(dsTimeSlips, "timeslips")
            daTimeSlips.InsertCommand = cb.GetInsertCommand()
            Try
                daTimeSlips.UpdateCommand = cb.GetUpdateCommand()
            Catch ex2 As Exception
                tq = "UPDATE TODOLISTTIMESLIP SET ACTIONDATE = ?, TS_STATUS = ?, T_TIMEIN = ?, T_TIMEOUT = ?, UNITS = ?, NOTES = ?, SIGNATURE = ?, COVERSTHRU = ?, SIGNOFFDATE = ?, RESP_KEY = ?, DATE_RANGE = ?, REVISIONDATE = ?, BILPROCEDU = ?, BILPRODUCT = ?, BILUNITCOST = ?, BILUNITMSUR = ?, BILPROVR_KEY = ?, BILCOMMENTS = ?, ENROLL_KEY = ?, BILEXPDATE = ?, BILPROCMODI = ?, BILPROCKEY = ? WHERE TIMESLIP_KEY = ? "
                daTimeSlips.UpdateCommand = New OdbcCommand(tq, ToDoListConnection)
                '  0. ACTIONDATE, 
                daTimeSlips.UpdateCommand.Parameters.Add("@ACTIONDATE", OdbcType.DateTime)
                daTimeSlips.UpdateCommand.Parameters(0).SourceColumn = "ACTIONDATE"
                '  1. TS_STATUS,
                daTimeSlips.UpdateCommand.Parameters.Add("@TS_STATUS", OdbcType.Char)
                daTimeSlips.UpdateCommand.Parameters(1).SourceColumn = "TS_STATUS"
                '  2. T_TIMEIN, 
                daTimeSlips.UpdateCommand.Parameters.Add("@T_TIMEIN", OdbcType.SmallDateTime)
                daTimeSlips.UpdateCommand.Parameters(2).SourceColumn = "T_TIMEIN"
                '  3. T_TIMEOUT, 
                daTimeSlips.UpdateCommand.Parameters.Add("@T_TIMEOUT", OdbcType.SmallDateTime)
                daTimeSlips.UpdateCommand.Parameters(3).SourceColumn = "T_TIMEOUT"
                '  4. UNITS, 
                daTimeSlips.UpdateCommand.Parameters.Add("@UNITS", OdbcType.Int)
                daTimeSlips.UpdateCommand.Parameters(4).SourceColumn = "UNITS"
                '  5. NOTES, 
                daTimeSlips.UpdateCommand.Parameters.Add("@NOTES", OdbcType.Text)
                daTimeSlips.UpdateCommand.Parameters(5).SourceColumn = "NOTES"
                '  6. SIGNATURE, 
                daTimeSlips.UpdateCommand.Parameters.Add("@SIGNATURE", OdbcType.Text)
                daTimeSlips.UpdateCommand.Parameters(5).SourceColumn = "SIGNATURE"
                '  7. COVERSTHRU, 
                daTimeSlips.UpdateCommand.Parameters.Add("@COVERSTHRU", OdbcType.DateTime)
                daTimeSlips.UpdateCommand.Parameters(6).SourceColumn = "COVERSTHRU"
                '  8. SIGNOFFDATE, 
                daTimeSlips.UpdateCommand.Parameters.Add("@SIGNOFFDATE", OdbcType.DateTime)
                daTimeSlips.UpdateCommand.Parameters(7).SourceColumn = "SIGNOFFDATE"
                ' 11. RESP_KEY,
                daTimeSlips.UpdateCommand.Parameters.Add("@RESP_KEY", OdbcType.Int)
                daTimeSlips.UpdateCommand.Parameters(8).SourceColumn = "RESP_KEY"
                ' 12. DATE_RANGE,
                daTimeSlips.UpdateCommand.Parameters.Add("@DATE_RANGE", OdbcType.Bit)
                daTimeSlips.UpdateCommand.Parameters(9).SourceColumn = "DATE_RANGE"
                ' 13. REVISIONDATE,
                daTimeSlips.UpdateCommand.Parameters.Add("@REVISIONDATE", OdbcType.DateTime)
                daTimeSlips.UpdateCommand.Parameters(10).SourceColumn = "REVISIONDATE"
                ' 14. BILPROCEDU, 
                daTimeSlips.UpdateCommand.Parameters.Add("@BILPROCEDU", OdbcType.Char)
                daTimeSlips.UpdateCommand.Parameters(11).SourceColumn = "BILPROCEDU"
                ' 15. BILPRODUCT, 
                daTimeSlips.UpdateCommand.Parameters.Add("@BILPRODUCT", OdbcType.Char)
                daTimeSlips.UpdateCommand.Parameters(12).SourceColumn = "BILPRODUCT"
                ' 16. BILUNITCOST, 
                daTimeSlips.UpdateCommand.Parameters.Add("@BILUNITCOST", OdbcType.Double)
                daTimeSlips.UpdateCommand.Parameters(13).SourceColumn = "BILUNITCOST"
                ' 17. BILUNITMSUR, 
                daTimeSlips.UpdateCommand.Parameters.Add("@BILUNITMSUR", OdbcType.Char)
                daTimeSlips.UpdateCommand.Parameters(14).SourceColumn = "BILUNITMSUR"
                ' 18. BILPROVR_KEY, 
                daTimeSlips.UpdateCommand.Parameters.Add("@BILPROVR_KEY", OdbcType.Int)
                daTimeSlips.UpdateCommand.Parameters(15).SourceColumn = "BILPROVR_KEY"
                ' 19. BILCOMMENTS,
                daTimeSlips.UpdateCommand.Parameters.Add("@BILCOMMENTS", OdbcType.Text)
                daTimeSlips.UpdateCommand.Parameters(16).SourceColumn = "BILCOMMENTS"
                ' 20. ENROLL_KEY,
                daTimeSlips.UpdateCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                daTimeSlips.UpdateCommand.Parameters(17).SourceColumn = "ENROLL_KEY"
                ' 21. BILEXPDATE,
                daTimeSlips.UpdateCommand.Parameters.Add("@BILEXPDATE", OdbcType.DateTime)
                daTimeSlips.UpdateCommand.Parameters(18).SourceColumn = "BILEXPDATE"
                ' 22. BILPROCMODI,
                daTimeSlips.UpdateCommand.Parameters.Add("@BILPROCMODI", OdbcType.Char)
                daTimeSlips.UpdateCommand.Parameters(19).SourceColumn = "BILPROCMODI"
                ' 23. BILPROCKEY,
                daTimeSlips.UpdateCommand.Parameters.Add("@BILPROCKEY", OdbcType.Int)
                daTimeSlips.UpdateCommand.Parameters(20).SourceColumn = "BILPROCKEY"
                ' 24. TIMESLIP_KEY , 
                daTimeSlips.UpdateCommand.Parameters.Add("@TIMESLIP_KEY", OdbcType.Int)
                daTimeSlips.UpdateCommand.Parameters(21).SourceColumn = "TIMESLIP_KEY"
                daTimeSlips.UpdateCommand.Transaction = daTimeSlips.InsertCommand.Transaction
            End Try
            Try
                daTimeSlips.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                daTimeSlips.DeleteCommand = New OdbcCommand("DELETE TODOLISTTIMESLIP WHERE TIMESLIP_KEY = ?", TimeSlipsConnection)
                daTimeSlips.DeleteCommand.Parameters.Add("@TIMESLIP_KEY", OdbcType.Int)
                daTimeSlips.DeleteCommand.Parameters(0).Value = "TIMESLIP_KEY"
                daTimeSlips.DeleteCommand.Transaction = daToDoList.InsertCommand.Transaction
            End Try
            'With me.pageframe1.page2
            If dsTimeSlips.Tables(0).Rows.Count > 0 Then
                Dim Grid2RowDex As Integer = 0
                If Me.DataGrid2.CurrentRowIndex >= 0 Then
                    Grid2RowDex = Me.DataGrid2.CurrentRowIndex
                End If
                If dsTimeSlips.Tables(0).Rows(Grid2RowDex)(1).tolower.indexof("signed") >= 0 Then
                    Me.Label27.Text = "Signed By"
                    Me.g2Edit.Text = "Revise"
                    Me.g2Delete.Enabled = False '&&userissysadmin
                ElseIf dsTimeSlips.Tables(0).Rows(Grid2RowDex)(1).tolower.indexof("revi") >= 0 Then
                    Me.Label27.Text = "Revised By"
                    Me.g2Edit.Text = "Revise"
                    Me.g2Delete.Enabled = False '&&userissysadmin
                    Me.Label17.Visible = True
                    Me.TS_DateRevised.Visible = True
                Else
                    Me.Label27.Text = "Written By"
                    Me.g2Edit.Text = "Edit"
                    Me.g2Delete.Enabled = True
                End If
                If dsTimeSlips.Tables(0).Rows(Grid2RowDex)(12) = 1 Then 'if .gsel1.dataray[max(1,.gsel1.list.listindex),13]
                    Me.Label15.Text = "Covers"
                    Me.Label16.Text = "Through"
                Else
                    Me.Label15.Text = "Date Written"
                    Me.Label16.Text = "Service Provided"
                End If
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access TimeSlips table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select TimeSlips")
        End Try
        'Else
        '    Me.TabPage4.Enabled = False

        'Dim k As Integer
        'For k = 0 To dsToDoList.Tables("todolist").Rows.Count - 1
        '    If dsToDoList.Tables("todolist").Rows(k)(0).trim = Nothing Then 'Or dsToDoList.Tables("ToDoList").Rows(k)(0) = DBNull Then 'isnull(trim(this.dataray[k,1]))
        '        dsToDoList.Tables("todolist").Rows(k)(0) = ""
        '    End If
        'Next
        'If dsToDoList.Tables("todolist").Rows.Count = 0 Then
        '    Me.Spinner1.Value = 0
        'End If

    End Sub
    Private Sub cycleme()
        'With me.pAGEFRAME1.page1
        With Me
            Dim currDex As Integer = 0
            If .DataGrid1.CurrentRowIndex >= 0 Then
                currDex = .DataGrid1.CurrentRowIndex
            End If
            If dsToDoList.Tables(0).Rows.Count <= 0 Then
                .Label8.Visible = True
                .Label13.Visible = True
                .Spinner1.Visible = True
                .Spinner1.Value = 0
                .When_text.Visible = True
                .Mon_Begins.Visible = True
                .Mon_Ending.Visible = True
                '.gsel1.RowCount = 1
            ElseIf dsToDoList.Tables(0).Rows(currDex)(10) = 0 And dsToDoList.Tables(0).Rows(currDex)(9) = 0 Then 'case .gsel1.dataray[.gsel1.list.listindex,11]==0 and .gsel1.dataray[.gsel1.list.listindex,10]==0
                .Should_text.Text = "Once"
                .Label8.Visible = False
                .Label13.Visible = False
                .Spinner1.Visible = False
                .When_text.Visible = False
                .Mon_Begins.Visible = False
                .Mon_Ending.Visible = False
            ElseIf dsToDoList.Tables(0).Rows(currDex)(9) = -1 And dsToDoList.Tables(0).Rows(currDex)(10) = -1 Then 'case .gsel1.dataray[.gsel1.list.listindex,10]==-1 and .gsel1.dataray[.gsel1.list.listindex,11]==-1
                .Should_text.Text = "As Necessary"
                .Label8.Visible = False
                .Label13.Visible = False
                .Spinner1.Visible = False
                .When_text.Visible = False
                .Mon_Begins.Visible = False
                .Mon_Ending.Visible = False
            ElseIf dsToDoList.Tables(0).Rows(currDex)(10) = 0 And dsToDoList.Tables(0).Rows(currDex)(9) > 0 Then 'case .gsel1.dataray[.gsel1.list.listindex,11]==0 and .gsel1.dataray[.gsel1.list.listindex,10] > 0
                .Label8.Visible = True
                .Label13.Visible = True
                .Spinner1.Visible = True
                .When_text.Visible = True
                .Mon_Begins.Visible = True
                .Mon_Ending.Visible = True
                If dsToDoList.Tables(0).Rows(currDex)(9) = 1 Then 'if .gsel1.dataray[.gsel1.list.listindex,10]==1
                    .Should_text.Text = "Every"
                    .Spinner1.Value = 1
                    .When_text.Text = "Month"
                Else
                    .Should_text.Text = "Every"
                    .Spinner1.Value = dsToDoList.Tables(0).Rows(currDex)(9) '.gsel1.dataray[.gsel1.list.listindex,10]
                    .When_text.Text = "Months"
                End If
            ElseIf dsToDoList.Tables(0).Rows(currDex)(9) = 0 And dsToDoList.Tables(0).Rows(currDex)(10) > 0 Then 'case .gsel1.dataray[.gsel1.list.listindex,10]==0 and .gsel1.dataray[.gsel1.list.listindex,11] > 0
                .Label8.Visible = True
                .Label13.Visible = True
                .Spinner1.Visible = True
                .When_text.Visible = True
                .Mon_Begins.Visible = True
                .Mon_Ending.Visible = True
                If dsToDoList.Tables(0).Rows(currDex)(10) = 1 Then '.gsel1.dataray[.gsel1.list.listindex,11]==1
                    .Should_text.Text = "Every"
                    .Spinner1.Value = 1
                    .When_text.Text = "Day"
                Else
                    .Should_text.Text = "Every"
                    .Spinner1.Value = dsToDoList.Tables(0).Rows(currDex)(10) '.gsel1.dataray[.gsel1.list.listindex,11]
                    .When_text.Text = "Days"
                End If
            Else
                If dsToDoList.Tables(0).Rows(currDex)(19) > 0 Then '.gsel1.dataray[max(1,.gsel1.list.listindex),20]>0
                    .Command1.Enabled = True
                Else
                    .Command1.Enabled = False
                End If
                .Completed.Visible = True
                .Mon_Begins.Visible = True
                .Mon_Ending.Visible = True
                .Spinner1.Visible = True
                .When_text.Visible = True
            End If

            Dim foundassessmentkey As Integer = -9
            Dim z As Integer
            If dsToDoList.Tables(0).Rows.Count > 0 Then
                For z = 0 To allAssess.GetUpperBound(0)
                    If allAssess(z).AssessKey = dsToDoList.Tables(0).Rows(currDex)(19) Then
                        foundassessmentkey = z
                        Exit For
                    End If
                Next
            End If

            'foundassessmentkey=ascan(allassess,.gsel1.dataray[max(1,.gsel1.list.listindex),20])
            If foundassessmentkey >= 0 Then
                .Combo4.SelectedIndex = z '.Combo4.listindex = asubscript(allAssess, foundassessmentkey, 1)
            Else
                .Combo4.SelectedText = "" '0 '.Combo4.listindex = 0
            End If
        End With

    End Sub
    Private Sub LoadRays()
        Dim BillConnection As New OdbcConnection(strconn)
        Dim BillCmd As New Odbc.OdbcCommand
        Dim daBillInfo As New OdbcDataAdapter
        Dim dsBillInfo As New DataSet
        Try
            BillConnection.Open()
            BillCmd = BillConnection.CreateCommand
            Dim tq As String = ""
            If gbHaveEZClaimServer Then
                tq = "SELECT ProcDescription, ProcCode, ProcProductCode, ProcModifier, ProcCharge, ProcID  FROM [" + strEZClaimServer.ToUpper.Trim + "]...[Procedure Code Library] as b ORDER BY b.ProcCode"
                Try
                    BillCmd.CommandText = tq
                    daBillInfo.SelectCommand = BillCmd
                    daBillInfo.Fill(dsBillInfo, "billinfo")
                    If dsBillInfo.Tables("billinfo").Rows.Count > 0 Then
                        Dim BillInfoRow As DataRow
                        ReDim aBillInfo(dsBillInfo.Tables("billinfo").Rows.Count - 1, 5)
                        Dim aBillInfoDex As Integer = 0
                        For Each BillInfoRow In dsBillInfo.Tables("billinfo").Rows
                            aBillInfo(aBillInfoDex, 0) = BillInfoRow("ProcDescription").trim
                            aBillInfo(aBillInfoDex, 1) = BillInfoRow("ProcCode").trim
                            aBillInfo(aBillInfoDex, 2) = BillInfoRow("ProcProductCode").trim
                            aBillInfo(aBillInfoDex, 3) = BillInfoRow("ProcModifier").trim
                            aBillInfo(aBillInfoDex, 4) = BillInfoRow("ProcCharge").ToString.Trim  'str(oRays.fields(4).value,9,2)
                            aBillInfo(aBillInfoDex, 5) = BillInfoRow("ProcID").trim
                            aBillInfoDex = aBillInfoDex + 1
                        Next
                    Else
                        aBillInfo(0, 0) = ""
                        aBillInfo(0, 1) = ""
                        aBillInfo(0, 2) = ""
                        aBillInfo(0, 3) = ""
                        aBillInfo(0, 4) = 0.0
                        aBillInfo(0, 5) = ""
                    End If
                Catch ex As Exception
                    MsgBox("Error:  Unable to select Product and Procedure codes from EZ Claim" & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OKOnly, "Get Info from EZ Claim")
                    aBillInfo(0, 0) = ""
                    aBillInfo(0, 1) = ""
                    aBillInfo(0, 2) = ""
                    aBillInfo(0, 3) = ""
                    aBillInfo(0, 4) = 0.0
                    aBillInfo(0, 5) = ""
                End Try
            End If
            tq = "select item from piklist where rtrim(fieldd)='BILLING UNIT TYPES'"
            Try
                BillCmd.CommandText = tq
                daBillInfo.SelectCommand = BillCmd
                daBillInfo.Fill(dsBillInfo, "unittypes")
                If dsBillInfo.Tables("unittypes").Rows.Count > 0 Then
                    Dim BillInfoRow As DataRow
                    ReDim UnitTypeRay(dsBillInfo.Tables("unittypes").Rows.Count - 1)
                    Dim UnitTypeRayDex As Integer = 0
                    For Each BillInfoRow In dsBillInfo.Tables("unittypes").Rows
                        UnitTypeRay(UnitTypeRayDex) = BillInfoRow("item").trim
                        UnitTypeRayDex = UnitTypeRayDex + 1
                    Next
                Else
                    UnitTypeRay(0) = ""
                End If
            Catch ex As Exception
                MsgBox("Error:  Unable to select from PIKLIST where fieldd = 'BILLING UNIT TYPES'" & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OKOnly, "Select PIKLIST")
                UnitTypeRay(0) = ""
            End Try
            dropconn(BillConnection)
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Create Connection")
            UnitTypeRay(0) = ""
            aBillInfo(0, 0) = ""
            aBillInfo(0, 1) = ""
            aBillInfo(0, 2) = ""
            aBillInfo(0, 3) = ""
            aBillInfo(0, 4) = 0.0
            aBillInfo(0, 5) = ""
        End Try
    End Sub
    Private Function GetToDoListConnection() As OdbcConnection
        Try
            ToDoListConnection.Open()
            ToDoListCmd = ToDoListConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Create ToDoList Connection")
        End Try
        Return ToDoListConnection
    End Function
    Private Function GetTimeSlipsConnection() As OdbcConnection
        Try
            TimeSlipsConnection.Open()
            TimeSlipsCmd = TimeSlipsConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Create TimeSlips Connection")
        End Try
        Return TimeSlipsConnection
    End Function

    Private Sub DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.CurrentCellChanged
        Me.BindingContext(dsTimeSlips.Tables("timeslips")).EndCurrentEdit()
        daTimeSlips.Update(dsTimeSlips.Tables("timeslips"))
        dsTimeSlips.Clear()
        LoadTimeSlips()
        If Me.DataGrid1.CurrentRowIndex >= 0 Then
            If dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(21) = 1 Then
                Me.Label4.Text = "Timeslips should be done"
                Dim z As Integer
                For z = 1 To UnitTypeRay.GetUpperBound(0)
                    If dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(17) = UnitTypeRay(z).substring(1, 1) Then 'me.pAGEFRAME1.page2.gsel1.dataray[max(1,me.pageframe1.page2.gsel1.list.listindex),18]=Subs(me.unittyperay[z],1,1)
                        Me.Combo1.SelectedIndex = z 'pAGEFRAME1.page2.combo1.ListIndex = z
                        'Me.pAGEFRAME1.page2.combo1.Refresh()
                    End If
                Next
                'With Me.pAGEFRAME1.page2
                With Me
                    If dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(17) = "D" Or dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(17) = "U" Or dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(17) = "H" Then 'If .gsel1.dataray[max(1,.gsel1.list.listindex),18]="D" Or .gsel1.dataray[max(1,.gsel1.list.listindex),18]="U" Or .gsel1.dataray[max(1,.gsel1.list.listindex),18]="H"
                        .Label21.Visible = True
                        .Label20.Visible = True
                        .TimeIn.Visible = True
                        .TimeOut.Visible = True
                    Else
                        .Label21.Visible = False
                        .Label20.Visible = False
                        .TimeIn.Visible = False
                        .TimeOut.Visible = False
                    End If
                    .Check2.Visible = dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(20) > 0 '.gsel1.dataray[max(1,.gsel1.list.listindex),21]>0
                    .Check2.Checked = dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(20) > 0 '.gsel1.dataray[max(1,.gsel1.list.listindex),21]>0
                    .Text5.Visible = .Check2.Visible
                    .Text7.Visible = .Check2.Visible
                    .Text8.Visible = .Check2.Visible
                    .Text6.Visible = .Check2.Visible
                    .modi_label.Visible = .Check2.Visible
                    .Modi1.Visible = .Check2.Visible
                    .Combo4.Visible = .Check2.Visible
                    .Label11.Visible = .Check2.Visible
                    .Label13.Visible = .Check2.Visible
                    .Label14.Visible = .Check2.Visible
                    .Label15.Visible = .Check2.Visible
                    .Label16.Visible = .Check2.Visible
                    If .Check2.Visible Then
                        Dim procfound As Boolean = False
                        For z = 1 To aBillInfo.GetUpperBound(0) 'Alen(Me.productcodes, 1)
                            If dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(14).trim = aBillInfo(z, 1).trim And _
                               dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(15).trim = aBillInfo(z, 2).trim And _
                               dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(22).trim = aBillInfo(z, 3).trim Then '      If Trim(.gsel1.dataray[max(1,.gsel1.list.ListIndex),15])=Trim(me.productcodes[z,2]) And Trim(.gsel1.dataray[max(1,.gsel1.list.ListIndex),16])=Trim(me.productcodes[z,3]) And Trim(.gsel1.dataray[max(1,.gsel1.list.ListIndex),23])=Trim(me.productcodes[z,4])
                                .Combo4.SelectedIndex = z
                                .Combo4.Refresh()
                                .Text7.Refresh()
                                .Text8.Refresh()
                                .Text6.Refresh()
                                .Modi1.Refresh()
                                procfound = True
                                Exit For
                            End If
                        Next
                        If Not procfound Then
                            .Combo4.SelectedIndex = 0
                            .Combo4.Refresh()
                            .Text7.Refresh()
                            .Text8.Refresh()
                            .Text6.Refresh()
                            .Modi1.Refresh()
                        End If
                    End If
                    If dsTimeSlips.Tables(0).Rows.Count > 0 Then '.gsel1.rowcount > 0 Then
                        .DataGrid2.CurrentRowIndex = 1 '.gsel1.List.ListIndex = 1
                        'If "Revi"$.gsel1.dataray[max(1,.gsel1.list.listindex),2]
                        '    .Label6.Caption = "Revised Date"
                        'Else
                        '    .Label6.Caption = "Note Date"
                        'End If
                    Else
                        .g2Edit.Enabled = False
                        .g2Insert.Enabled = True
                        .g2Delete.Enabled = False
                    End If
                    If dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(12) = 1 Then '.gsel1.dataray[max(1,.gsel1.list.listindex),13]
                        .Label15.Text = "Covers"
                        .Label6.Text = "Through"
                    Else
                        .Label15.Text = "Date Written"
                        .Label16.Text = "Service Provided"
                    End If
                End With
            Else
                Me.Label4.Text = "Notes should be done"
            End If
        End If
        Me.DataGrid2.Refresh()
        cycleme()

    End Sub
    Private Sub TabControl1_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles TabControl1.SelectedIndexChanged
        ' Check Credentials Here

        'If CredentialCheck.Checked = True And _
        'TabControl1.SelectedTab Is TabPage2 Then
        '    TabControl1.SelectedTab = TabPage2
        'ElseIf CredentialCheck.Checked = False _
        'And TabControl1.SelectedTab Is TabPage2 Then
        '    MessageBox.Show _
        '   ("Unable to load tab. You have insufficient access privileges.")
        '    TabControl1.SelectedTab = TabPage3
        'End If
        If InToDoEdit Then
            If TabControl1.SelectedTab Is TabPage2 Then
                TabControl1.SelectedTab = TabPage1
                'Else
                '    TabControl1.SelectedTab = TabPage2
            End If
        ElseIf InTSEdit Then
            If TabControl1.SelectedTab Is TabPage1 Then
                TabControl1.SelectedTab = TabPage2
                'Else
                '    TabControl1.SelectedTab = TabPage2
            End If
        Else
            If dsToDoList.Tables(0).Rows.Count > 0 AndAlso dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(21) = 1 Then
                'If Me.DataGrid1.CurrentRowIndex >= 0 AndAlso dsToDoList.Tables(0).Rows(0)(21) = 1 Then
                'If dsToDoList.Tables(0).Rows(0)(21) = 1 Then
                If TabControl1.SelectedTab Is TabPage2 Then
                    TabControl1.SelectedTab = TabPage2
                Else
                    TabControl1.SelectedTab = TabPage1
                End If
                'Else
                TabControl1.SelectedTab = TabPage1
                'End If
            Else
                TabControl1.SelectedTab = TabPage1
            End If
        End If



    End Sub


    Private Sub g1OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1OK.Click
        'local(holdsource, 
        Dim savedex, holdlistindex As Integer
        holdlistindex = Me.DataGrid1.CurrentRowIndex
        With Me 'thisform.pAGEFRAME1.page1
            .instructions_Edit.ReadOnly = True
            .instructions_Edit.BackColor = DisabledBackColor
            .instructions_Edit.ForeColor = DisabledForeColor
            .notes_Edit.ReadOnly = True
            .notes_Edit.BackColor = DisabledBackColor
            .notes_Edit.ForeColor = DisabledForeColor
            .Command1.Enabled = False
            MyBase.btnSpellChkr.Enabled = False
            .Completed.Enabled = False
            If dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(17) = 0 Then '.dataray[.list.ListIndex,18]=0
                If dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(22) = 1 And dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(5) = #1/1/1900# Then '.dataray[.list.ListIndex,23] and ctod(.dataray[.list.ListIndex,6])>ctod('01/01/1900')
                    If mblocksign Then
                        .notestosigncount = .notestosigncount + 1
                        ReDim Preserve notestosignray(notestosigncount, 2)
                        notestosignray(notestosigncount, 0) = dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(29) '.dataray[.list.listindex,alen(.dataray,2)]
                        notestosignray(notestosigncount, 1) = dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(6) '.dataray[.list.listindex,7]
                    Else
                        Dim ServObjSignForm As ServObjSign
                        ServObjSignForm.ShowDialog()
                        If Not dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(23).trim Is Nothing Then '  ""<>trim(.dataray[.list.listindex,24])
                            dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(24) = Now '.dataray[.list.listindex,25]=dtoc(date())
                            .g1Edit.Enabled = False
                            If dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(25).trim Is Nothing Then '""=trim(.dataray[.list.listindex,26])
                                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(25) = "Original - Signed"
                            ElseIf dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(25).indexof("Original") >= 0 Then '$.dataray[.list.listindex,26]
                                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(25) = "Original - Signed"
                            ElseIf dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(25).indexof("Revision") >= 0 Then '$.dataray[.list.listindex,26]
                                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(25) = "Revision - Signed"
                            End If
                        Else
                            If dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(25).trim Is Nothing Then '""=trim(.dataray[.list.listindex,26])
                                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(25) = "Original - Completed"
                            ElseIf dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(25).indexof("Original") >= 0 Then '$.dataray[.list.listindex,26]
                                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(25) = "Original - Completed"
                            ElseIf dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(25).indexof("Revision") >= 0 Then '$.dataray[.list.listindex,26]
                                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(25) = "Revision - Completed"
                            End If
                        End If
                    End If
                End If
            End If
        End With
        If dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(5) = #1/1/1900# Then 'ctod(thisform.pageframe1.page1.gsel1.dataray(thisform.pageframe1.page1.gsel1.list.ListIndex,6))>ctod('01/01/1900')
            dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(26) = Now 'thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.ListIndex,27]=datetime()
        End If
        With Me 'thisform.pAGEFRAME1.page1.gsel1
            If dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(18) Is Nothing And dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(5) > #1/1/1900# Then
                wascompleted()
                If Me.DataGrid1.CurrentRowIndex > dsToDoList.Tables(0).Rows.Count - 1 Then '.list.listindex > .rowcount - 1 Then
                    Me.DataGrid1.CurrentRowIndex = dsToDoList.Tables(0).Rows.Count - 1 '.list.listindex = .rowcount - 1
                End If
                '            If dsToDoList.Tables(0).Rows.Count = 0 Then 'alen(.dataray, 1) = 1 Then
                '                If .rowcount = 1 Then
                '                    For y = 1 To alen(.dataray, 2)
                '      if .fieltype[y]="L"
                '        .dataray[1,y]=false
                '      elseif .fieltype[y]="D"
                '        .dataray[1,y]=""
                '      elseif .fieltype[y]="N"
                '        .dataray[1,y]=0
                '                        Else
                '        .dataray[1,y]=""
                '                        End If
                '                        .changeflags([y] = True)
                '                    Next
                '                    thisform.pAGEFRAME1.page1.should_Text.value = ""
                '                    thisform.pAGEFRAME1.page1.spinner1.value = 0
                '                    thisform.pAGEFRAME1.page1.when_Text.value = ""
                '                End If
                '            Else
                '                adel(.dataray, max(1, .list.listindex))
                '  dimension .dataray[max(1,alen(.dataray,1)-1),alen(.dataray,2)]
                '            End If
                '            .rowcount = .rowcount - 1
                'dimension .dataray[max(1,.rowcount),alen(thisform.pageframe1.page1.gsel1.dataray,2)]
                '            holdsource = .list.rowsource
                '            .list.rowsource = ""
                '            .list.rowsource = holdsource
                '            .refreshthis()
            End If
        End With
        dsToDoList.Tables("todolist").Rows(Me.DataGrid1.CurrentRowIndex).EndEdit()
        daToDoList.Update(dsToDoList.Tables("todolist"))
        InToDoEdit = False
        Me.g1Cancel.Visible = False
        Me.g1OK.Visible = False
        Me.g1Edit.Visible = True
        'thisform.pageframe1.page1.gsel1.list.listindex = min(holdlistindex, thisform.pageframe1.page1.gsel1.rowcount)
        cycleme()
        'thisform.pageframe1.page1.gsel1.refreshthis()
        'this.refresh()
        'wc = pauser(0.08)
        'if thisform.pageframe1.page1.gsel1.dataray[max(1,thisform.pAGEFRAME1.page1.gsel1.list.ListIndex),22]=true then
        '    thisform.pageframe1.page2.Enabled = True
        'Else
        '    thisform.pageframe1.page2.Enabled = False
        'End If

    End Sub

    Private Sub g1Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Cancel.Click
        Me.BindingContext(dsToDoList.Tables("todolist")).CancelCurrentEdit()
        dsToDoList.Tables("todolist").Rows(DataGrid1.CurrentRowIndex).CancelEdit()
        dsToDoList.Tables("todolist").Rows(DataGrid1.CurrentRowIndex).RejectChanges()
        Dim cm As CurrencyManager = DirectCast(Me.BindingContext(DataGrid1.DataSource, DataGrid1.DataMember), CurrencyManager)
        cm.Refresh()
        Me.DataGrid1.Refresh()
        With Me 'thisform.pAGEFRAME1.page1
            .btnSpellChkr.Enabled = False
            .Completed.Enabled = False
            .Command1.Enabled = False
            .instructions_Edit.ReadOnly = True
            .instructions_Edit.BackColor = DisabledBackColor
            .instructions_Edit.ForeColor = DisabledForeColor
            .notes_Edit.ReadOnly = True
            .notes_Edit.BackColor = DisabledBackColor
            .notes_Edit.ForeColor = DisabledForeColor
        End With
        InToDoEdit = False
        Me.g1Cancel.Visible = False
        Me.g1OK.Visible = False
        Me.g1Edit.Visible = True

    End Sub

    Private Sub g1Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Edit.Click
        InToDoEdit = True
        dsToDoList.Tables("todolist").Rows(DataGrid1.CurrentRowIndex).BeginEdit()
        Me.g1Cancel.Visible = True
        Me.g1OK.Visible = True
        Me.g1Edit.Visible = False
        With Me 'thisform.pAGEFRAME1.page1
            .notes_Edit.ReadOnly = False
            .notes_Edit.BackColor = .objno_Text.BackColor
            .notes_Edit.ForeColor = .objno_Text.ForeColor
            .Completed.Enabled = True
            If dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(19) > 0 Then 'thisform.pAGEFRAME1.page1.gsel1.dataray[max(1,thisform.pAGEFRAME1.page1.gsel1.list.listindex),20]>0
                .Command1.Enabled = True
            Else
                .Command1.Enabled = False
            End If
        End With

    End Sub

    Private Sub Completed_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Completed.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Completed_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Completed.Validating
        If Me.Completed.Value >= dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(3) And Me.Completed.Value <= Now() Then
            e.Cancel = False
        Else
            Dim usersaid As MsgBoxResult
            usersaid = MsgBox("This date must be between " + dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(3).ToString + " and today." + Chr(13) + "Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OKCancel)
            If usersaid = MsgBoxResult.Cancel Then
                g1Cancel_Click(sender, e)
            Else
                e.Cancel = False
            End If
        End If

    End Sub

    Private Sub notes_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles notes_Edit.GotFocus
        If Me.g1OK.Visible Then
            Me.btnSpellChkr.Enabled = True
            TextToCheck = Me.notes_Edit.Text
            ControlBeingChecked = Me.notes_Edit
        Else
            Me.btnSpellChkr.Enabled = False
        End If

    End Sub

    Private Sub notes_Edit_KeyPress(ByVal sender As Object, ByVal e As System.Windows.Forms.KeyPressEventArgs) Handles notes_Edit.KeyPress
        'LPARAMETERS(nKeyCode, nShiftAltCtrl)
        'If nkeycode = -6 Then
        '    nodefault()
        '    getconn()
        '    oOldNotes = oConnection.Execute("Select top 1 notes from servobj where client_key=" + LTrim(Str(openclikey)) + " and objno='" + thisform.pageframe1.page1.objno_text.Value + "' and target<'" + thisform.pageframe1.page1.target_Text.Value + "' and completed>'01/01/1900'")
        '    If not oOldNotes.eof Then
        '        this.Value = Trim(this.Value) + oOldNotes.Fields("NOTES").value
        '        this.SelStart = Len(this.Value)
        '        this.refresh()
        '    End If
        '    oOldNotes.close()
        '    oOldNotes = ""
        '    release(oOldNotes)
        '    dropconn(oConnection)
        'End If

    End Sub


    Private Sub Combo4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Combo4.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Combo4_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Combo4.SelectedIndexChanged
        If Me.DataGrid1.CurrentRowIndex >= 0 Then
            Dim z As Integer
            Dim FoundAssessKey As Boolean = False
            For z = 1 To allAssess.GetUpperBound(0)
                If allAssess(z).Assessment = Me.Combo4.SelectedText Then
                    FoundAssessKey = True
                    Exit For
                End If
            Next
            If FoundAssessKey Then
                If dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(19) <> allAssess(z).AssessKey Then
                    dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(19) = allAssess(z).AssessKey '  thisform.pAGEFRAME1.page1.gsel1.dataray[max(1,thisform.pAGEFRAME1.page1.gsel1.list.listindex),14]=allassess[asubscript(allassess,wk,1),2]
                End If
            Else
                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(19) = 0
            End If
            If dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(19) > 0 Then
                Me.Command1.Enabled = True
            Else
                Me.Command1.Enabled = False
            End If
        End If
    End Sub

    Private Sub Command1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Command1.Click

        Dim rightsok As String = ""
        If Not permitted("ASSESSMENTS_DONE", "INSERT") Then
            rightsok = rightsok + "ASSESSMENTS_DONE - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENTS_DONE", "UPDATE") Then
            rightsok = rightsok + "ASSESSMENTS_DONE - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENTS_DONE", "SELECT") Then
            rightsok = rightsok + "ASSESSMENTS_DONE - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENT_SECTION_DONE", "INSERT") Then
            rightsok = rightsok + "ASSESSMENT_SECTION_DONE - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENT_SECTION_DONE", "UPDATE") Then
            rightsok = rightsok + "ASSESSMENT_SECTION_DONE - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENT_SECTION_DONE", "SELECT") Then
            rightsok = rightsok + "ASSESSMENT_SECTION_DONE - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENT_ANSWERS", "INSERT") Then
            rightsok = rightsok + "ASSESSMENT_ANSWERS - INSERT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENT_ANSWERS", "UPDATE") Then
            rightsok = rightsok + "ASSESSMENT_ANSWERS - UPDATE" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENT_ANSWERS", "SELECT") Then
            rightsok = rightsok + "ASSESSMENT_ANSWERS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENTS", "SELECT") Then
            rightsok = rightsok + "ASSESSMENTS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESS_SECTION", "SELECT") Then
            rightsok = rightsok + "ASSESS_SECTION - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSQUES", "SELECT") Then
            rightsok = rightsok + "ASSESSQUES - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASPOSANSWR", "SELECT") Then
            rightsok = rightsok + "ASPOSANSWR - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("NEEDS", "SELECT") Then
            rightsok = rightsok + "NEEDS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("STRENGTHS", "SELECT") Then
            rightsok = rightsok + "STRENGTHS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("RECOMMENDATIONS", "SELECT") Then
            rightsok = rightsok + "RECOMMENDATIONS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("SERVOBJ", "SELECT") Then
            rightsok = rightsok + "SERVOBJ - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("OBJECTIV", "SELECT") Then
            rightsok = rightsok + "OBJECTIV - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSISDEV", "SELECT") Then
            rightsok = rightsok + "ASSISDEV - SELECT" + Chr(13) + Chr(10)
        End If
        If "" = rightsok Then
            Dim holdopenclikey As Integer = openclikey
            Me.Visible = False
            fromtodo = True
            fromplans = False
            With Me 'ToDoForm.pageframe1.page1.gsel1
                openclikey = dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(12) '.dataray[max(1,.list.listindex),13]
                AssessmentKey = dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(19)
                AsmDoneKey = dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(20)
                ServObjKey = dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(29)
                'do form assessor with .dataray[max(1,.list.listindex),20], .dataray[max(1,.list.listindex),21], .dataray[max(1,.list.listindex),alen(thisform.pageframe1.page1.gsel1.dataray,2)]
                Dim AssessorForm As Assessor
                AssessorForm.ShowDialog()

            End With
            openclikey = holdopenclikey
            Me.Visible = True
            '	1. objno,
            '	2. title,
            '	3. rtrim(clients.fname)+' '+rtrim(clients.lname) as clifull,
            '	4. startdate,
            '	5. target,
            '	6. completed,
            '	7. objective,
            '	8. cyclemon,
            '	9. cycleday,
            '	10. notes,
            '	11. servobj.resp_key,
            '	12. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull
            '	13. discipline, 
            '	14. assessment_key, 
            '	15. asmdone_key, 
            '	16. servobj_key 
        End If
        If "" <> rightsok Then
            MsgBox("You do not have sufficient rights to perform this function" + Chr(13) + Chr(10) + "Please make sure you have the following rights which are necessary to perform this function:" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + rightsok, MsgBoxStyle.Exclamation + MsgBoxStyle.OKOnly)
        End If

    End Sub
    Private Sub wascompleted()
        '        local(diffdays)
        '        With thisform.pAGEFRAME1.page1
        '  diffdays=.gsel1.dataray[.gsel1.list.listindex,16]
        '            foundit = False
        '            dodupeone = False
        '            donewfolder = False
        '            inexfolder = True
        '  do getconn
        ''	    oConnection = CreateObject("adodb.connection")
        ''	    oConnection.ConnectionString="PROVIDER=SQLOLEDB;SERVER="+trim(odbcservername)+";DATABASE="+trim(odbcdatabase)+";UID="+trim(odbcusername)+";PWD="+trim(loginpass)+";"
        ''	    oConnection.Open
        '  if .gsel1.dataray[.gsel1.list.listindex,18]>0 and  permitted("PLANS","INSERT")
        '                    oPlans = CreateObject("ADODB.Recordset")
        '                    oPlans.ActiveConnection = oConnection
        '    oPlans.Open("select effective, meet_time, plan_key from plans where client_key = "+ltrim(str(thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,13]))+" order by effective desc", , 1, 3)
        '                    noplansatall = oPlans.eof
        '                    nxplankey = 0
        '    nxplan={}
        '                    oThisPlan = CreateObject("ADODB.Recordset")
        '                    oThisPlan.ActiveConnection = oConnection
        '    oThisPlan.Open("select effective, meet_time, plan_key from plans where plan_key = "+ltrim(str(thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,18]))+" order by effective desc", , 1, 3)
        '                    If Not oThisPlan.eof Then
        '                        oNextPlan = CreateObject("ADODB.Recordset")
        '                        oNextPlan.ActiveConnection = oConnection
        '      oNextPlan.Open("select effective, meet_time, plan_key from plans where effective> '"+dtoc(ttod(oThisPlan.fields("effective").value))+"' and client_key = "+ltrim(str(thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,13]))+" order by effective ", , 1, 3)
        '                        inexfolder = False
        '*      .newplancount=oNextPlan.recordcount
        '                        For z = 1 To thisform.newplancount
        '        if thisform.newplans[z,3]=.gsel1.dataray[.gsel1.list.listindex,13] and  thisform.newplans[z,1]>ttod(oThisPlan.fields("effective").value)
        '                                inexfolder = True
        '                            End If
        '                        Next
        '                        If Not oNextPlan.eof Then
        '        sobjn=.gsel1.dataray[.gsel1.list.listindex,1]
        '                            If Not inexfolder Then
        '                                oServobj = CreateObject("ADODB.Recordset")
        '                                oServobj.ActiveConnection = oConnection
        '          oServobj.Open("select objno from servobj where client_key = "+ltrim(str(.gsel1.dataray[.gsel1.list.listindex,13]))+" and objno = '"+ltrim(sobjn)+"' and plan_key = "+ltrim(str(oNextPlan.fields("plan_key").value)), , 1, 3)
        '                                inexfolder = Not oServobj.eof
        '                            End If
        '                        End If
        '                        oNextPlan.close()
        '                        oNextPlan = ""
        '                    End If
        '                    oThisPlan.close()
        '                    oThisPlan = ""
        '                End If
        '                endwith()
        '                With thisform.pAGEFRAME1.page1.gsel1
        '  sobjn=.dataray[.list.listindex,1]
        '  isevery=.dataray[.list.listindex,10]>0 or  .dataray[.list.listindex,11]>0
        '    targnow=.dataray[.list.listindex,5]
        '    starton1st=day(ctod(.dataray[.list.listindex,4]))=1 and  .dataray[.list.listindex,10]>0 and  .dataray[.list.listindex,11]=0
        '    newtarg=iif(.dataray[.list.listindex,18]>0 and  (.dataray[.list.listindex,10]>11 or  .dataray[.list.listindex,11]>350),ctod(.dataray[.list.listindex,6])+1,ctod(targnow)+1)
        '    backstart=newtarg-.dataray[.list.listindex,16]
        '    if .dataray[.list.listindex,10]>0
        '                        dayoffset = Day(newtarg) - 1
        '      newtarg=firstday(newtarg,.dataray[.list.listindex,10])-1
        '                        newtarg = newtarg + dayoffset
        '                    End If
        '    iselement=.dataray[.list.listindex,18]>0
        '                    If isevery Then
        '                        If iselement Then
        '                            If Not inexfolder Then
        '                                donewfolder = True
        '                            End If
        '                        Else
        '                            dodupeone = True
        '                        End If
        '                    Else
        '                        If Not inexfolder Then
        '                            donewfolder = True
        '                        End If
        '                    End If
        '  do case
        '    CASE not  isevery
        '    case dodupeone
        '                        a = alen(.dataray, 1)
        '      mclifull=.dataray[.list.listindex,3]
        '                        monend = ""
        '      monbegin=iif(""<>trim(dtos(ctod(.dataray[.list.listindex,7]))),dtoc(ctod(.dataray[.list.listindex,8])+1),"")
        '      if .dataray[.list.listindex,10]>0 or .dataray[.list.listindex,11]>0
        '        monend=iif(""<>trim(dtos(ctod(.dataray[.list.listindex,8]))),iif(.dataray[.list.listindex,10]>0,dtoc(gomonth(ctod(.dataray[.list.listindex,8]),.dataray[.list.listindex,10])),dtoc(ctod(.dataray[.list.listindex,8])+.dataray[.list.listindex,11])),"")
        '                            If "" <> monend Then
        '          if day(ctod(.dataray[.list.listindex,8])+1)=1
        '                                    Do While Day(ctod(monend) + 1) <> 1
        '                                        monend = dtoc(ctod(monend) + 1)
        '                                        enddo()
        '          endif
        '                            End If
        '                        End If
        '      *start=iif(""<>monbegin,monbegin,iif(.dataray[.list.listindex,10]>0,dtoc(gomonth(ctod(.dataray[.list.listindex,4]),.dataray[.list.listindex,10])),dtoc(ctod(.dataray[.list.listindex,4])+.dataray[.list.listindex,11])))
        '      start=iif(""<>trim(dtos(ctod(monend))),dtoc(ctod(monend)+1),iif(.dataray[.list.listindex,10]>0,dtoc(gomonth(ctod(.dataray[.list.listindex,4]),.dataray[.list.listindex,10])),dtoc(ctod(.dataray[.list.listindex,4])+.dataray[.list.listindex,11])))
        '*tdate=dtoc(ctod(start)+.dataray[.list.listindex,16])
        '      *tdate=dtoc(ctod(start)+.dataray[.list.listindex,16])
        '      newdaycomp=iif(day(ctod(.dataray[.list.listindex,5]))-day(ctod(.dataray[.list.listindex,4]))>0,day(ctod(.dataray[.list.listindex,5]))-day(ctod(.dataray[.list.listindex,4])),1)
        '                        tdate = dtoc(ctod(Start) + newdaycomp)
        '      if ctod(start)<=date()
        '                            a = a + 1
        '        dimension .dataray[a,alen(.dataray,2)]
        '        .dataray[a,1]=.dataray[.list.listindex,1]
        '        .dataray[a,2]=.dataray[.list.listindex,2]
        '        .dataray[a,3]=mclifull
        '        .dataray[a,4]=start
        '        .dataray[a,5]=tdate
        '        .dataray[a,6]=""
        '        .dataray[a,7]=monbegin
        '        .dataray[a,8]=monend
        '        .dataray[a,9]=.dataray[.list.listindex,9]
        '        .dataray[a,10]=.dataray[.list.listindex,10]
        '        .dataray[a,11]=.dataray[.list.listindex,11]
        '        .dataray[a,12]=""
        '        .dataray[a,13]=.dataray[.list.listindex,13]
        '        .dataray[a,14]=.dataray[.list.listindex,14]
        '        .dataray[a,15]=.dataray[.list.listindex,15]
        '        .dataray[a,16]=newdaycomp
        '        .dataray[a,17]=.dataray[.list.listindex,17]
        '        .dataray[a,18]=.dataray[.list.listindex,18]
        '        .dataray[a,19]=""
        '        .dataray[a,20]=getakey("SERVOBJ")
        '        .dataray[a,21]=.dataray[.list.listindex,21]
        '        .dataray[a,22]=.dataray[.list.listindex,22]
        '        .dataray[a,23]=.dataray[.list.listindex,23]
        '        .dataray[a,24]=""
        '        .dataray[a,25]=""
        '        .dataray[a,26]="Original"
        '        .dataray[a,27]=ctot("01/01/1900")
        '        .dataray[a,28]=.dataray[.list.listindex,28]
        '        .dataray[a,29]=0
        '                            .rowcount = .rowcount + 1
        '        noteholder=.dataray[a,12]
        '                        End If
        '      if ctod(start)<=date()
        '                            insmodi = "insert servobj (objno, title, startdate, target, objective, cyclemon, cycleday, notes, mon_begins, mon_ending, client_key, resp_key, daycomp, discipline, plan_key,in_review,executed,so_state,enroll_key,servobj_key) "
        '        insmodi=insmodi+"VALUES('"+strtran(trim(.dataray[a,1]),"'","''")
        '        insmodi=insmodi+"', '"+strtran(trim(.dataray[a,2]),"'","''")+"', '"+start+"', '"+tdate+"', '"+strtran(trim(.dataray[a,9]),"'","''")+"', "
        '        insmodi=insmodi+ltrim(str(.dataray[a,10]))+", "+ltrim(str(.dataray[a,11]))+", '"+strtran(trim(.dataray[a,12]),"'","''")+"', '"+monbegin+"', '"+monend+"', "+ltrim(str(.dataray[a,13]))+", "
        '        insmodi=insmodi+ltrim(str(.dataray[a,14]))+", "+ltrim(str(.dataray[a,16]))+", '"+strtran(trim(.dataray[a,17]),"'","''")+"', "+ltrim(str(.dataray[a,18]))+", "+iif(.dataray[a,28],'1','0')+", "
        '        insmodi=insmodi+"'01/01/1900','Original', "+ltrim(str(.dataray[1,29]))+", "
        '                        Else
        '        * the new dataray row wasn't created, therefor we need to create the insert from a combination of the old values
        '        * and the computed values!!
        '                            insmodi = "insert servobj (objno, title, startdate, target, objective, cyclemon, cycleday, notes, mon_begins, mon_ending, client_key, resp_key, daycomp, discipline, plan_key,in_review,executed,so_state,enroll_key,servobj_key) "
        '        insmodi=insmodi+"VALUES('"+strtran(trim(.dataray[.list.listindex,1]),"'","''")
        '        insmodi=insmodi+"', '"+strtran(trim(.dataray[.list.listindex,2]),"'","''")+"', '"+start+"', '"+tdate+"', '"+strtran(trim(.dataray[.list.listindex,9]),"'","''")+"', "
        '        insmodi=insmodi+ltrim(str(.dataray[.list.listindex,10]))+", "+ltrim(str(.dataray[.list.listindex,11]))+", '"+strtran(trim(.dataray[.list.listindex,12]),"'","''")+"', '"+monbegin+"', '"+monend+"', "+ltrim(str(.dataray[.list.listindex,13]))+", "
        '        insmodi=insmodi+ltrim(str(.dataray[.list.listindex,14]))+", "+ltrim(str(newdaycomp))+", '"+strtran(trim(.dataray[.list.listindex,17]),"'","''")+"', "+ltrim(str(.dataray[.list.listindex,18]))+", "+iif(.dataray[.list.listindex,28],'1','0')+", "
        '        insmodi=insmodi+"'01/01/1900','Original', "+ltrim(str(.dataray[1,29]))+", "
        '                        End If
        '                        With thisform.pAGEFRAME1.page1
        '                            insmodi = insmodi + LTrim(Str(-(thisform.deferredupdatecount + 1))) + ")"
        '                            thisform.deferredupdatecount = thisform.deferredupdatecount + 1
        '        dimension thisform.deferredupdates[thisform.deferredupdatecount]
        '        thisform.deferredupdates[thisform.deferredupdatecount]=insmodi
        '                            endwith()
        '    case donewfolder
        '                            oNewPlan = CreateObject("ADODB.Recordset")
        '                            oNewPlan.ActiveConnection = oConnection
        '                            bubble = "select servobj.objno,servobj.title,rtrim(clients.fname)+' '+rtrim(clients.lname) as clifull,servobj.cycleday,servobj.startdate,target,completed,objective,cyclemon,cycleday,notes,servobj.resp_key,"
        '                            bubble = bubble + "rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,servobj.discipline,servobj.client_key,servobj.daycomp,0 as doahead,servobj.servobj_key,mpf_key,servobj.plan_key from servobj left outer join clients on "
        '                            bubble = bubble + "clients.client_key=servobj.client_key left outer join staff on servobj.resp_key=staff.staff_key where plan_key=(select top 1 plan_key from plans where client_key="
        '      bubble=bubble+ltrim(str(thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,13]))
        '                            bubble = bubble + " order by plans.effective desc) order by servobj.objno"
        '                            oNewPlan.Open(bubble, , 1, 3)
        '                            elog = ""
        '      For Each Error In oConnection.Errors
        '        if error.number<>0
        '          elog=elog+Error.Description+" (Error #"+ltrim(str(Error.Number,14))+")"+chr(13)+chr(10)
        '                                End If
        '      Next Error
        '                            If "" <> elog Then
        '                                timedmessage(elog)
        '                            End If
        '                            If Not oNewPlan.eof Then
        '                                .list.interactivechange()
        '                                newtarg = dtoc(newtarg)
        '                                If Not noplansatall Then
        '                                    tdate = newtarg
        '                                    effdate = tdate
        '                                    meet = oPlans.fields("meet_time").value
        '                                    oPlans.close()
        '                                    oPlans = ""
        '                                    If mmakefolder = "Never make next year's folder" Then
        '                                    ElseIf mmakefolder = "Always make next year's folder" Then
        '            do form newplanedit3
        '                                            else
        '                                            If timedmessage("There is no plan folder to hold the next assignment.  Create a new plan folder? ", 36) = 6 Then
        '              do form newplanedit3
        '            endif
        '                                            endif
        '                                End If
        '                                    oNewPlan.close()
        '                                    oNewPlan = ""
        '                                End If
        '                                endcase()
        '  do dropconn
        '                                    endwith()

    End Sub
    Private Sub tsEnabler(ByVal param As Boolean)
        With Me
            .DataGrid2.ReadOnly = Not param
            .DataGrid2.AllowNavigation = Not param
            .DataGrid2.Enabled = Not param
            .TimeSlipNotes.ReadOnly = Not param
            If param Then
                .TimeSlipNotes.BackColor = ActiveBackColor
                .TimeSlipNotes.ForeColor = ActiveForeColor
            Else
                .TimeSlipNotes.BackColor = DisabledBackColor
                .TimeSlipNotes.ForeColor = DisabledForeColor
            End If
            .TS_Date1.Enabled = param
            .TS_Date2.Enabled = param
            .Combo1.Enabled = param
            .TimeIn.Enabled = param
            .TimeOut.Enabled = param
            .Units.Enabled = param
            .Text1.Enabled = False
            .Check1.Enabled = param
            .Check2.Visible = gbHaveEZClaimServer
            .Check2.Enabled = param And gbHaveEZClaimServer
        End With

    End Sub

    Private Sub Check2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Check2.CheckedChanged
        With Me
            If .Check2.CheckState = CheckState.Checked Then
                .GroupBox1.Visible = True
                .TS_Combo4.Visible = True
                .Text5.Visible = True
                .Text6.Visible = True
                .Text7.Visible = True
                .Text8.Visible = True
                .Modi1.Visible = True
                .Label28.Visible = True
                .Label23.Visible = True
                .Label18.Visible = True
                .Label24.Visible = True
                .Label25.Visible = True
                .modi_label.Visible = True
                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(20) = dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(28) 'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),21]=thisform.pageframe1.page1.gsel1.dataray[max(1,thisform.pageframe1.page1.gsel1.list.ListIndex),29]
            Else
                .GroupBox1.Visible = False
                .TS_Combo4.Visible = False
                .Text5.Visible = False
                .Text7.Visible = False
                .Text8.Visible = False
                .Modi1.Visible = False
                .Text6.Visible = False
                .Label28.Visible = False
                .Label23.Visible = False
                .Label18.Visible = False
                .Label24.Visible = False
                .Label25.Visible = False
                .modi_label.Visible = False
                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(14) = "" 'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),15]=""
                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(15) = "" 'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),16]=""
                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(16) = 0 'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),17]=0
                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(17) = "" 'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),18]=""
                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(18) = "" 'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),19]=""
                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(19) = "" 'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),20]=""
                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(20) = 0 'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),21]=0
                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(21) = "" 'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),22]=""
                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(22) = "" 'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),23]=""
                dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(23) = 0 'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),23]=0
            End If

        End With
    End Sub

    Private Sub DataGrid2_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.CurrentCellChanged
        If dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(1).tolower.indexof("signed") >= 0 Then
            Me.Label27.Text = "Signed By"
            Me.g2Edit.Text = "Revise"
            Me.g2Delete.Enabled = False '&&userissysadmin
        ElseIf dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(1).tolower.indexof("revi") >= 0 Then
            Me.Label27.Text = "Revised By"
            Me.g2Edit.Text = "Revise"
            Me.g2Delete.Enabled = False '&&userissysadmin
            Me.Label17.Visible = True
            Me.TS_DateRevised.Visible = True
        Else
            Me.Label27.Text = "Written By"
            Me.g2Edit.Text = "Edit"
            Me.g2Delete.Enabled = True
        End If
        If dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(12) = 1 Then 'if .gsel1.dataray[max(1,.gsel1.list.listindex),13]
            Me.Label15.Text = "Covers"
            Me.Label16.Text = "Through"
        Else
            Me.Label15.Text = "Date Written"
            Me.Label16.Text = "Service Provided"
        End If

        With Me
            If dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(17) = "D" Or dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(17) = "U" Or dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(17) = "H" Then 'if .gsel1.dataray[max(1,.gsel1.list.listindex),18]="D" or .gsel1.dataray[max(1,.gsel1.list.listindex),18]="U" or .gsel1.dataray[max(1,.gsel1.list.listindex),18]="H"
                .Label21.Visible = True
                .Label20.Visible = True
                .TimeIn.Visible = True
                .TimeOut.Visible = True
            Else
                .Label21.Visible = False
                .Label20.Visible = False
                .TimeIn.Visible = False
                .TimeOut.Visible = False
            End If
            If dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(28) > 0 Then 'thisform.pageframe1.page1.gsel1.dataray[max(1,thisform.pageframe1.page1.gsel1.list.ListIndex),29]>0
                .Check2.Visible = True
                .Check2.Checked = dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(20) '.gsel1.dataray[max(1,.gsel1.list.listindex),21]>0'&&true
                .Label28.Visible = .Check2.Checked
                .Label23.Visible = .Check2.Checked
                .Label18.Visible = .Check2.Checked
                .Label24.Visible = .Check2.Checked
                .Label25.Visible = .Check2.Checked
                .TS_Combo4.Visible = .Check2.Checked
                .Text5.Visible = .Check2.Checked
                .Text7.Visible = .Check2.Checked
                .Text8.Visible = .Check2.Checked
                .Text6.Visible = .Check2.Checked
                .modi_label.Visible = .Check2.Checked
                .Modi1.Visible = .Check2.Checked
                Dim ProcFound As Boolean = False
                Dim z As Integer = 1
                If .Check2.Checked Then
                    For z = 1 To aBillInfo.GetUpperBound(0) 'alen(thisform.productcodes, 1)
                        If dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(14).trim = aBillInfo(z, 1).trim And dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(15).trim = aBillInfo(z, 2).trim And dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(22).trim = aBillInfo(z, 3).trim Then  '        if trim(.gsel1.dataray[max(1,.gsel1.list.ListIndex),15])=trim(thisform.productcodes[z,2]) and trim(.gsel1.dataray[max(1,.gsel1.list.ListIndex),16])=trim(thisform.productcodes[z,3]) and trim(.gsel1.dataray[max(1,.gsel1.list.ListIndex),23])=trim(thisform.productcodes[z,4])
                            .TS_Combo4.SelectedIndex = z
                            '.Combo4.Refresh()
                            '.Text7.Refresh()
                            '.Text8.Refresh()
                            '.Text6.Refresh()
                            '.Modi1.Refresh()
                            ProcFound = True
                        End If
                    Next
                    If Not ProcFound Then
                        .TS_Combo4.SelectedIndex = 0
                        '.Combo4.Refresh()
                        '.Text7.Refresh()
                        '.Text8.Refresh()
                        '.Text6.Refresh()
                        '.Modi1.Refresh()
                    End If
                End If
            Else
                .Check2.Visible = False
                .Label28.Visible = False
                .Label23.Visible = False
                .Label18.Visible = False
                .Label24.Visible = False
                .Label25.Visible = False
                .TS_Combo4.Visible = False
                .Text5.Visible = False
                .Text7.Visible = False
                .Text8.Visible = False
                .Text6.Visible = False
                .modi_label.Visible = False
                .Modi1.Visible = False
            End If
        End With
    End Sub

    Private Sub g2OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2OK.Click
        InTSEdit = False
        With Me 'thisform.pAGEFRAME1.page2.gsel1
            If mblocksign Then
                notestosigncount = notestosigncount + 1
                ReDim Preserve notestosignray(notestosigncount, 2)
                notestosignray(notestosigncount, 0) = dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(29) '.dataray[.list.listindex,alen(.dataray,2)]
                notestosignray(notestosigncount, 1) = dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(5) '.dataray[.list.listindex,6]
            Else
                'do form servslipsign
                Dim TimeSlipSignForm As TimeSlipSign
                TimeSlipSignForm.ShowDialog()
            End If
            If dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(1).trim = "" Then '=TRIM(.dataray[.list.listindex,2])
                dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(2) = "Original" '.dataray[.list.listindex,2]="Original"
            End If
            If dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(8).trim = "" Then '=.dataray[.list.listindex,9]
                dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(8) = Now '.dataray[.list.listindex,9]=dtoc(date())
            End If
            If dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(6).trim <> "" Then '<>.dataray[.list.listindex,7]
                If dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(2).tolower.indexof("draft") >= 0 Then '$.dataray[.list.listindex,2]
                    dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(2).replace("Draft", "Signed") '.dataray[.list.listindex,2]=strtran(.dataray[.list.listindex,2],"Draft","Signed")
                Else
                    dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(2) = dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(2) + " - Signed" '.dataray[.list.listindex,2]=.dataray[.list.listindex,2]+" - Signed"
                End If
            Else
                If Not dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(2).tolower.indexof("draft") >= 0 Then ' "Draft"$.dataray[.list.listindex,2]
                    dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(2) = dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(2) + " - Draft" '.dataray[.list.listindex,2]=.dataray[.list.listindex,2]+" - Draft"
                End If
            End If
        End With
        Me.g2Edit.Text = "Revise"
        'this.parent.defersave(this.parent.foreignkeyvalue[1])
        'dodefault()
        'this.parent.refreshthis()
        dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex).EndEdit()
        daTimeSlips.Update(dsTimeSlips.Tables(0))
        Me.g2Insert.Text = "Insert"
        tsEnabler(False)

        With Me 'thisform.pageframe1.page2
            If dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex)(2).tolower.indexof("signed") >= 0 Then '"Signed"$.gsel1.dataray[.gsel1.list.listindex,2]
                .Label27.Text = "Signed By"
                .g2Edit.Text = "Revise"
                .g2Delete.Enabled = False
            Else
                .Label27.Text = "Written By"
                .g2Edit.Text = "Edit"
                .g2Edit.Enabled = False
            End If
        End With
    End Sub

    Private Sub g2Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Cancel.Click
        Me.BindingContext(dsTimeSlips.Tables(0)).CancelCurrentEdit()
        dsTimeSlips.Tables(0).Rows(DataGrid2.CurrentRowIndex).RejectChanges()
        If InTSEdit Then
            dsTimeSlips.Tables(0).Rows(DataGrid2.CurrentRowIndex).CancelEdit()
        Else
            Me.BindingContext(dsTimeSlips.Tables(0)).RemoveAt(DataGrid2.CurrentRowIndex)
        End If
        Dim cm As CurrencyManager = DirectCast(Me.BindingContext(DataGrid2.DataSource, DataGrid2.DataMember), CurrencyManager)
        cm.Refresh()
        Me.DataGrid2.Refresh()
        tsEnabler(False)

        'thisform.pageframe1.page2.gsel1.list.interactivechange()
        'thisform.pageframe1.page1.Enabled = True

        InTSEdit = False

    End Sub

    Private Sub g2Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Insert.Click
        With Me
            InTSEdit = True
            .DataGrid2.ReadOnly = False
            .DataGrid2.AllowNavigation = True
            .DataGrid2.Enabled = True
            Try
                .BindingContext(dsTimeSlips.Tables(0)).EndCurrentEdit()
                .BindingContext(dsTimeSlips.Tables(0)).Position = .BindingContext(dsTimeSlips.Tables(0)).Count - 1
                .BindingContext(dsTimeSlips.Tables(0)).AddNew()
                .BindingContext(dsTimeSlips.Tables(0)).Position = .BindingContext(dsTimeSlips.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsTimeSlips.Tables(0)).Position
                dsTimeSlips.Tables(0).Rows(NewRowDex)(0) = Now ' 0. actiondate,
                dsTimeSlips.Tables(0).Rows(NewRowDex)(1) = "Original" ' 1. ts_status, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(2) = Now ' 2. timein, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(3) = Now ' 3. timeout, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(4) = 0 ' 4. units, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(5) = "" ' 5. notes, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(6) = "" ' 6. signature, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(7) = Now ' 7. coversthru, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(8) = #1/1/1900#   ' 8. signoffdate, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(9) = dsToDoList.Tables(0).Rows(.DataGrid1.CurrentRowIndex)(29)  ' 9. servobj_key, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(10) = userlast.Trim + "," + userfirst.Trim + " " + usermiddle.Trim '10. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as writer, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(11) = userstafky  '11. resp_key, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(12) = 0  '12. date_range, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(13) = #1/1/1900#   '13. revisiondate, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(14) = ""  '14. bilprocedu, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(15) = ""  '15. bilproduct, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(16) = 0  '16. bilunitcost, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(17) = 0  '17. bilunitmsur, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(18) = 0  '18. bilprovr_key, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(19) = ""  '19. bilcomments, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(20) = 0  '20. enroll_key, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(21) = #1/1/1900#   '21. bilexpdate, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(22) = ""  '22. bilprocmodi, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(23) = 0  '23. bilprockey, 
                dsTimeSlips.Tables(0).Rows(NewRowDex)(24) = -1  '24. timeslip_key 

                .DataGrid2.CurrentRowIndex = .BindingContext(dsTimeSlips.Tables(0)).Count - 1
                .DataGrid2.Refresh()
                .Refresh()
                dsTimeSlips.Tables(0).Rows(.DataGrid2.CurrentRowIndex)(12) = GetaKey("ToDoListTimeslip")
            Catch ex As Exception

            End Try
            tsEnabler(True)
            .g2Delete.Visible = False
            .g2Insert.Visible = False
            .g2Edit.Visible = False
            .g2OK.Visible = True
            .g2Cancel.Visible = True
            .Label15.Text = "Date Written"
            .Label16.Text = "Date Service Provided"
            .Check1.Enabled = True
            .Check2.Visible = gbHaveEZClaimServer And dsToDoList.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(28) > 0 'Thisform.pageframe1.page1.gsel1.dataray[max(1,thisform.pageframe1.page1.gsel1.list.ListIndex),29]>0
            If .Check2.Visible Then
                .Check2.Enabled = True
                .Check2.CheckState = CheckState.Unchecked
                dsTimeSlips.Tables(0).Rows(.DataGrid2.CurrentRowIndex)(20) = dsToDoList.Tables(0).Rows(.DataGrid1.CurrentRowIndex)(28) '.gsel1.dataray[max(1,.gsel1.list.ListIndex),21]=Thisform.pageframe1.page1.gsel1.dataray[max(1,thisform.pageframe1.page1.gsel1.list.ListIndex),29]
            End If
            .Label28.Visible = .Check2.Visible
            .Label23.Visible = .Check2.Visible
            .Label18.Visible = .Check2.Visible
            .Label24.Visible = .Check2.Visible
            .Label25.Visible = .Check2.Visible
            .TS_Combo4.Visible = .Check2.Visible
            .modi_label.Visible = .Check2.Visible
            .Modi1.Visible = .Check2.Visible
            If .TS_Combo4.Visible Then
                Dim EnrollConnection As New OdbcConnection(strconn)
                Dim EnrollCmd As New Odbc.OdbcCommand
                Dim daEnroll As New OdbcDataAdapter
                Dim dsEnroll As New DataSet
                Try
                    EnrollConnection.Open()
                    EnrollCmd = EnrollConnection.CreateCommand
                    Dim tq As String = "select bilprocedu, bilproduct, bilprocmodi, bilunitmsur from enroll where enroll_key=" + dsToDoList.Tables(0).Rows(.DataGrid1.CurrentRowIndex)(28).ToString.Trim 'Ltrim(Str(Thisform.pageframe1.page1.gsel1.dataray[max(1,thisform.pageframe1.page1.gsel1.list.ListIndex),29]))
                    Try
                        EnrollCmd.CommandText = tq
                        daEnroll.SelectCommand = EnrollCmd
                        daEnroll.Fill(dsEnroll, "Enroll")
                        Dim zz, z As Integer
                        If dsEnroll.Tables("Enroll").Rows.Count > 0 Then
                            Dim EnrollRow As DataRow
                            For Each EnrollRow In dsEnroll.Tables("Enroll").Rows
                                For z = 0 To aBillInfo.GetUpperBound(0)
                                    If aBillInfo(z, 0) = EnrollRow("ProcDescription").trim And _
                                       aBillInfo(z, 1) = EnrollRow("ProcCode").trim And _
                                       aBillInfo(z, 2) = EnrollRow("ProcProductCode").trim And _
                                       aBillInfo(z, 3) = EnrollRow("ProcModifier").trim And _
                                       aBillInfo(z, 4) = EnrollRow("ProcCharge").ToString.Trim And _
                                       aBillInfo(z, 5) = EnrollRow("ProcID").trim Then
                                        .TS_Combo4.SelectedIndex = z
                                        .Combo1.SelectedIndex = 0
                                        Dim UtypeFound As Boolean = True
                                        For zz = 1 To UnitTypeRay.GetUpperBound(0)
                                            If EnrollRow("bilunitmsur").trim = UnitTypeRay(zz).substring(1, 1) Then
                                                .Combo1.SelectedIndex = z
                                                Exit For
                                            End If
                                        Next
                                        Exit Try
                                    End If

                                Next
                            Next
                        Else
                            .TS_Combo4.SelectedIndex = 0
                            .Combo1.SelectedIndex = 0
                        End If
                    Catch ex As Exception
                        MsgBox("Error:  Unable to locate Enrollment record" & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OKOnly, "Select Enroll")
                    End Try
                    dropconn(EnrollConnection)
                Catch ex As Exception
                    MsgBox("Error:  Unable to establish database connection!" & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OKOnly, "Select Enroll")
                End Try
            End If
            .Text5.Visible = .Check2.Visible
            .Text7.Visible = .Check2.Visible
            .Text8.Visible = .Check2.Visible
            .Text6.Visible = .Check2.Visible
            .modi_label.Visible = .Check2.Visible
            .Modi1.Visible = .Check2.Visible
            .Combo4.Enabled = .Check2.Visible
            .Text5.Enabled = False
            .Text7.Enabled = False
            .Text8.Enabled = False
            .Text6.Enabled = False
            .TS_Date1.Focus()
        End With

    End Sub

    Private Sub g2Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Edit.Click
        InTSEdit = True
        With Me
            If dsTimeSlips.Tables(0).Rows(.DataGrid2.CurrentRowIndex)(1).tolower.indexof("signed") >= 0 Or _
               dsTimeSlips.Tables(0).Rows(.DataGrid2.CurrentRowIndex)(1).tolower.indexof("revision") >= 0 Then
                If dsTimeSlips.Tables(0).Rows.Count >= 0 Then
                    Try
                        Dim CurrPosition As Integer = .BindingContext(dsTimeSlips.Tables(0)).Position
                        .BindingContext(dsTimeSlips.Tables(0)).Position = .BindingContext(dsTimeSlips.Tables(0)).Count - 1
                        .BindingContext(dsTimeSlips.Tables(0)).AddNew()
                        .BindingContext(dsTimeSlips.Tables(0)).Position = .BindingContext(dsTimeSlips.Tables(0)).Count - 1
                        Dim NewRowDex As Integer = .BindingContext(dsTimeSlips.Tables(0)).Position
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(0) = dsTimeSlips.Tables(0).Rows(CurrPosition)(0)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(1) = "Revision - Draft"
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(2) = dsTimeSlips.Tables(0).Rows(CurrPosition)(2)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(3) = dsTimeSlips.Tables(0).Rows(CurrPosition)(3)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(4) = dsTimeSlips.Tables(0).Rows(CurrPosition)(4)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(5) = dsTimeSlips.Tables(0).Rows(CurrPosition)(5)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(6) = ""
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(7) = dsTimeSlips.Tables(0).Rows(CurrPosition)(7)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(8) = #1/1/1900#
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(9) = dsTimeSlips.Tables(0).Rows(CurrPosition)(9)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(10) = dsTimeSlips.Tables(0).Rows(CurrPosition)(10)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(11) = dsTimeSlips.Tables(0).Rows(CurrPosition)(11)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(12) = dsTimeSlips.Tables(0).Rows(CurrPosition)(12)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(13) = dsTimeSlips.Tables(0).Rows(CurrPosition)(13)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(14) = dsTimeSlips.Tables(0).Rows(CurrPosition)(14)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(15) = dsTimeSlips.Tables(0).Rows(CurrPosition)(15)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(16) = dsTimeSlips.Tables(0).Rows(CurrPosition)(16)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(17) = dsTimeSlips.Tables(0).Rows(CurrPosition)(17)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(18) = dsTimeSlips.Tables(0).Rows(CurrPosition)(18)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(19) = dsTimeSlips.Tables(0).Rows(CurrPosition)(19)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(20) = dsTimeSlips.Tables(0).Rows(CurrPosition)(20)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(21) = dsTimeSlips.Tables(0).Rows(CurrPosition)(21)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(22) = dsTimeSlips.Tables(0).Rows(CurrPosition)(22)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(23) = dsTimeSlips.Tables(0).Rows(CurrPosition)(23)
                        dsTimeSlips.Tables(0).Rows(NewRowDex)(24) = -1  '24. timeslip_key 

                        ' zero out bilprockey on the original timeslip so that it won't be pulled for billing
                        dsTimeSlips.Tables(0).Rows(CurrPosition)(23) = 0

                        .DataGrid2.CurrentRowIndex = .BindingContext(dsTimeSlips.Tables(0)).Count - 1
                        .DataGrid2.Refresh()
                        .Refresh()
                        dsTimeSlips.Tables(0).Rows(.DataGrid2.CurrentRowIndex)(12) = GetaKey("ToDoListTimeslip")

                    Catch ex As Exception

                    End Try
                End If

                .Label27.Text = "Revised By"
                .Label17.Visible = True
                .TS_DateRevised.Visible = True
            End If
            tsEnabler(True)
            .Check2.Visible = gbHaveEZClaimServer And dsToDoList.Tables(0).Rows(.DataGrid1.CurrentRowIndex)(28) > 0 ' Thisform.pageframe1.page1.gsel1.dataray[max(1,thisform.pageframe1.page1.gsel1.list.ListIndex),29]>0
            .Check2.Enabled = .Check2.Visible
            .Label28.Visible = .Check2.Visible
            .Label23.Visible = .Check2.Visible
            .Label18.Visible = .Check2.Visible
            .Label24.Visible = .Check2.Visible
            .Label25.Visible = .Check2.Visible
            .TS_Combo4.Visible = .Check2.Visible
            .Text5.Visible = .Check2.Visible
            .Text7.Visible = .Check2.Visible
            .Text8.Visible = .Check2.Visible
            .Text6.Visible = .Check2.Visible
            .modi_label.Visible = .Check2.Visible
            .Modi1.Visible = .Check2.Visible
            .Combo4.Enabled = .Check2.Visible
            .Text5.Enabled = False
            .Text7.Enabled = False
            .Text8.Enabled = False
            .Text6.Enabled = False
            .Modi1.Enabled = False
            .Check1.Enabled = True
            If .TS_Combo4.Visible Then
                Dim procfound As Boolean = False
                Dim z As Integer
                For z = 1 To aBillInfo.GetUpperBound(0) 'Alen(Thisform.productcodes, 1)
                    If dsTimeSlips.Tables(0).Rows(.DataGrid2.CurrentRowIndex)(14).trim = aBillInfo(z, 1).trim And _
                       dsTimeSlips.Tables(0).Rows(.DataGrid2.CurrentRowIndex)(15).trim = aBillInfo(z, 2).trim And _
                       dsTimeSlips.Tables(0).Rows(.DataGrid2.CurrentRowIndex)(22).trim = aBillInfo(z, 3).trim Then
                        .TS_Combo4.SelectedIndex = z
                        procfound = True
                        Exit For
                    End If
                Next
                If Not procfound Then
                    .Combo4.SelectedIndex = 0
                    dsTimeSlips.Tables(0).Rows(.DataGrid2.CurrentRowIndex)(14) = "" '        Thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),15]=""
                    dsTimeSlips.Tables(0).Rows(.DataGrid2.CurrentRowIndex)(15) = "" '        Thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),16]=""
                    dsTimeSlips.Tables(0).Rows(.DataGrid2.CurrentRowIndex)(16) = 0 '        Thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),17]=0
                    dsTimeSlips.Tables(0).Rows(.DataGrid2.CurrentRowIndex)(22) = "" '        Thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),23]=""
                    dsTimeSlips.Tables(0).Rows(.DataGrid2.CurrentRowIndex)(23) = 0 '        Thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),24]=0
                    .Text6.Refresh()
                    .Text7.Refresh()
                    .Text8.Refresh()
                    .Modi1.Refresh()
                End If
                .Combo1.SelectedIndex = 0
                For z = 1 To UnitTypeRay.GetUpperBound(0)
                    If dsTimeSlips.Tables(0).Rows(.DataGrid2.CurrentRowIndex)(17) = UnitTypeRay(z).substring(1, 1) Then
                        .Combo1.SelectedIndex = z
                        Exit For
                    End If
                Next
            Else
                .Combo1.SelectedIndex = 0
            End If
        End With

    End Sub

    Private Sub g2Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Delete.Click
        Me.BindingContext(dsTimeSlips.Tables(0)).RemoveAt(Me.DataGrid2.CurrentRowIndex)
        dsTimeSlips.Tables(0).Rows(Me.DataGrid2.CurrentRowIndex).EndEdit()
        daTimeSlips.Update(dsTimeSlips.Tables(0))

        If dsTimeSlips.Tables(0).Rows.Count <= 0 Then 'thisform.pageframe1.page1.gsel1.rowcount <= 0 Then
            Me.Combo1.SelectedIndex = 0
            Me.Spinner1.Value = 0
        End If
        cycleme()

    End Sub

    Private Sub TimeOut_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TimeOut.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub TimeOut_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TimeOut.LostFocus
        With Me 'thisform.pageframe1.page2
            .Units.Text = Decimal.Floor(DateDiff(DateInterval.Minute, .TimeIn, .TimeOut) / 15) 'floor(((ctot(.TimeOut.Value) - ctot(.TimeIn.Value)) / 60) / 15)
            '.gsel1.dataray[.gsel1.list.ListIndex,5]=floor(((ctot(.timeout.value)-ctot(.timein.Value))/60)/15)
        End With
    End Sub

    Private Sub Check1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With Me 'thisform.pageframe1.page2
            If .Check1.CheckState = CheckState.Checked Then
                .Label15.Text = "Covers"
                .Label16.Text = "Through"
            Else
                .Label15.Text = "Date Written"
                .Label16.Text = "Service Provided"
            End If
        End With
    End Sub

    Private Sub Combo1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Combo1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Combo1_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Combo1.LostFocus
        With Me 'thisform.pageframe1.page2
            'If Trim(this.Value) = "D - Day" Or Trim(this.Value) = "U - Unit" Or Trim(this.Value) = "H - Hour" Then
            If .Combo1.SelectedText = "D - Day" Or _
               .Combo1.SelectedText = "U - Unit" Or _
               .Combo1.SelectedText = "H - Hour" Then
                .Label21.Visible = True
                .Label20.Visible = True
                .TimeIn.Visible = True
                .TimeOut.Visible = True
            Else
                .Label21.Visible = False
                .Label20.Visible = False
                .TimeIn.Visible = False
                .TimeOut.Visible = False
            End If
        End With
        dsTimeSlips.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(17) = Me.Combo1.SelectedText.Substring(1, 1) '  .dataray[max(1,.list.ListIndex),18]=subs(thisform.pageframe1.page2.combo1.Value,1,1)

    End Sub

    Private Sub Combo1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Combo1.SelectedIndexChanged
        With Me 'thisform.pageframe1.page2
            'If Trim(this.Value) = "D - Day" Or Trim(this.Value) = "U - Unit" Or Trim(this.Value) = "H - Hour" Then
            If .Combo1.SelectedText = "D - Day" Or _
               .Combo1.SelectedText = "U - Unit" Or _
               .Combo1.SelectedText = "H - Hour" Then
                .Label21.Visible = True
                .Label20.Visible = True
                .TimeIn.Visible = True
                .TimeOut.Visible = True
            Else
                .Label21.Visible = False
                .Label20.Visible = False
                .TimeIn.Visible = False
                .TimeOut.Visible = False
            End If
        End With
        dsTimeSlips.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(17) = Me.Combo1.SelectedText.Substring(1, 1) '  .dataray[max(1,.list.ListIndex),18]=subs(thisform.pageframe1.page2.combo1.Value,1,1)

    End Sub

    Private Sub TS_Combo4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TS_Combo4.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub TS_Combo4_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles TS_Combo4.SelectedIndexChanged
        With Me 'thisform.pageframe1.page2
            dsTimeSlips.Tables(0).Rows(.DataGrid1.CurrentRowIndex)(14) = aBillInfo(.TS_Combo4.SelectedIndex, 1) '[this.ListIndex,2]
            dsTimeSlips.Tables(0).Rows(.DataGrid1.CurrentRowIndex)(15) = aBillInfo(.TS_Combo4.SelectedIndex, 2)
            dsTimeSlips.Tables(0).Rows(.DataGrid1.CurrentRowIndex)(16) = aBillInfo(.TS_Combo4.SelectedIndex, 4) 'val(thisform.productcodes[this.ListIndex,5])
            dsTimeSlips.Tables(0).Rows(.DataGrid1.CurrentRowIndex)(22) = aBillInfo(.TS_Combo4.SelectedIndex, 3)
            dsTimeSlips.Tables(0).Rows(.DataGrid1.CurrentRowIndex)(23) = aBillInfo(.TS_Combo4.SelectedIndex, 5)
            .Text7.Refresh()
            .Text8.Refresh()
            .Text6.Refresh()
            .Modi1.Refresh()
        End With
    End Sub
    'Private Sub FormApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormApply.Click
    Public Overrides Sub OnApplyClick(ByVal e As System.EventArgs)
        Try
            Me.BindingContext(dsTimeSlips.Tables(0)).EndCurrentEdit()
            daTimeSlips.Update(dsTimeSlips.Tables(0))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly)
        End Try
        'If DeferredUpdateRay.GetUpperBound(0) > 0 Then
        '    Dim z As Integer
        '    For z = 0 To DeferredUpdateRay.GetUpperBound(0)
        '        If "" <> DeferredUpdateRay(z).Trim Then
        '            StaffCmd.CommandText = DeferredUpdateRay(z).Trim
        '            StaffCmd.ExecuteNonQuery()
        '        End If
        '    Next
        'End If
        Try
            TimeSlipsTrans.Commit()
            TimeSlipsTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save TimeSlip changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly)
        End Try
        dsTimeSlips.Tables(0).Rows(DataGrid2.CurrentRowIndex).AcceptChanges()

        Try
            Me.BindingContext(dsToDoList.Tables(0)).EndCurrentEdit()
            daToDoList.Update(dsToDoList.Tables(0))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly)
        End Try
        'If DeferredUpdateRay.GetUpperBound(0) > 0 Then
        '    Dim z As Integer
        '    For z = 0 To DeferredUpdateRay.GetUpperBound(0)
        '        If "" <> DeferredUpdateRay(z).Trim Then
        '            StaffCmd.CommandText = DeferredUpdateRay(z).Trim
        '            StaffCmd.ExecuteNonQuery()
        '        End If
        '    Next
        'End If
        Try
            ToDoListTrans.Commit()
            ToDoListTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save ServObj changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly)
        End Try
        dsToDoList.Tables(0).Rows(DataGrid1.CurrentRowIndex).AcceptChanges()


        dropconn(TimeSlipsConnection)
        dsTimeSlips.Clear()
        dropconn(ToDoListConnection)
        dsToDoList.Clear()
        LoadToDoList()
        LoadTimeSlips()
        'If glcustom_calif Then
        '   do rebuild_tsi
        'endif

    End Sub

    'Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)
        Try
            Me.BindingContext(dsTimeSlips.Tables(0)).EndCurrentEdit()
            daTimeSlips.Update(dsTimeSlips.Tables(0))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly)
        End Try
        'If DeferredUpdateRay.GetUpperBound(0) > 0 Then
        '    Dim z As Integer
        '    For z = 0 To DeferredUpdateRay.GetUpperBound(0)
        '        If "" <> DeferredUpdateRay(z).Trim Then
        '            StaffCmd.CommandText = DeferredUpdateRay(z).Trim
        '            StaffCmd.ExecuteNonQuery()
        '        End If
        '    Next
        'End If
        Try
            TimeSlipsTrans.Commit()
            TimeSlipsTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save TimeSlip changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly)
        End Try

        Try
            Me.BindingContext(dsToDoList.Tables(0)).EndCurrentEdit()
            daToDoList.Update(dsToDoList.Tables(0))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly)
        End Try
        'If DeferredUpdateRay.GetUpperBound(0) > 0 Then
        '    Dim z As Integer
        '    For z = 0 To DeferredUpdateRay.GetUpperBound(0)
        '        If "" <> DeferredUpdateRay(z).Trim Then
        '            StaffCmd.CommandText = DeferredUpdateRay(z).Trim
        '            StaffCmd.ExecuteNonQuery()
        '        End If
        '    Next
        'End If
        Try
            ToDoListTrans.Commit()
            ToDoListTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save ServObj changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly)
        End Try
        If fromgoals Or fromassess Or fromrec Then
            'fromgoalssonum=thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,27]
            'observe=false
        End If
        'If glcustom_calif Then
        '   do rebuild_tsi
        'endif

        dsTimeSlips.Clear()
        dsTimeSlips.Dispose()
        dsTimeSlips = Nothing
        daTimeSlips.Dispose()
        daTimeSlips = Nothing
        dsToDoList.Clear()
        dsToDoList.Dispose()
        dsToDoList = Nothing
        daToDoList.Dispose()
        daToDoList = Nothing
        MyBase.OnOkClick(e)
    End Sub

    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)
        TimeSlipsTrans.Rollback()
        ToDoListTrans.Rollback()
        dsTimeSlips.Clear()
        dsTimeSlips.Dispose()
        dsTimeSlips = Nothing
        daTimeSlips.Dispose()
        daTimeSlips = Nothing
        dsToDoList.Clear()
        dsToDoList.Dispose()
        dsToDoList = Nothing
        daToDoList.Dispose()
        daToDoList = Nothing
        MyBase.OnCancelClick(e)
    End Sub

    Private Sub DataGrid1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub g1Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Edit.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub g1OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1OK.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub g1Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Cancel.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub objno_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles objno_Text.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub title_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles title_Text.GotFocus
        MyBase.btnSpellChkr.Enabled = True
        TextToCheck = Me.title_Text.Text
        ControlBeingChecked = Me.title_Text
    End Sub

    Private Sub Start_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Start.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Target_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Target.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Completed_ValueChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Completed.ValueChanged

    End Sub

    Private Sub Resp_text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Resp_text.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Mon_Begins_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Mon_Begins.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Mon_Ending_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Mon_Ending.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Should_text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Should_text.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Spinner1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Spinner1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub When_text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles When_text.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Pickfly1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pickfly1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Command1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Command1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub instructions_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles instructions_Edit.GotFocus
        MyBase.btnSpellChkr.Enabled = True
        TextToCheck = Me.instructions_Edit.Text
        ControlBeingChecked = Me.instructions_Edit
    End Sub

    Private Sub DataGrid2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub g2Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Insert.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g2Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Edit.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g2Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Delete.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g2OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2OK.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g2Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Cancel.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Check1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Check1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub TS_Date1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TS_Date1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub TS_Date2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TS_Date2.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub TS_DateRevised_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TS_DateRevised.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Check2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Check2.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub TimeIn_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TimeIn.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Units_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Units.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Text7_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text7.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Text8_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text8.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Text5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text5.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Modi1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Modi1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Text6_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text6.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub TimeSlipNotes_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TimeSlipNotes.GotFocus
        MyBase.btnSpellChkr.Enabled = True
        TextToCheck = Me.TimeSlipNotes.Text
        ControlBeingChecked = Me.TimeSlipNotes
    End Sub
End Class
