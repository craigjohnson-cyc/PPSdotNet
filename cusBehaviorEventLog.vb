Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorEventLog

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oEventLog As cntEventLog

    'Friend origHeight As Integer
    'Friend origWidth As Integer
    'Friend MouseIsDown = 0

    'Data Adapters
    Friend daEvent As New OdbcDataAdapter
    Friend daPicture As New OdbcDataAdapter

    'Data Sets
    Friend dsEvent As New DataSet
    Friend dsPicture As New DataSet

    'Connections
    Private EventConnection As New OdbcConnection(strconn)
    Private PictureConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private EventCmd As OdbcCommand
    Private PictureCmd As OdbcCommand

    'ODBC Transactions
    Private EventTrans As OdbcTransaction
    Private PictureTrans As OdbcTransaction

    'Transaction Flags
    Friend PictureTransCommitted As Boolean
    Friend EventTransCommitted As Boolean

    Friend AllStaffTable As New DataTable

    Friend inedit As Boolean
    Friend author_checked As Boolean = False
    Friend discipline_checked As Boolean = False
    Friend category_checked As Boolean = False
    Friend date_checked As Boolean = False
    Friend viewcancel As Boolean = False

    Friend viewq As String = ""
    Friend author_clause As String = ""
    Friend category_clause As String = ""
    Friend discipline_clause As String = ""
    Friend date_clause As String = ""

    Friend OrigPicBoxWidth As Integer
    Friend OrigPicBoxHeight As Integer
    Private nCurrentCli As Integer = -9



    Friend Sub ActionOnEventLog_Load(ByRef oCtrl As cntEventLog, ByRef oForm As PPSDotNet.Form1)

        EventTransCommitted = True
        PictureTransCommitted = True

        oEventLog = oCtrl
        oMainForm = oForm

        ' Bind the various container controls 
        ' to procedures of this class
        '------------------------------------
        PerformLogicBindings()

        If openclikey <> nCurrentCli Then
            If nCurrentCli = -9 Then
                'Load Data
                '---------
                LoadEvents()
                LoadPictures()

                'Initial load, format container
                '------------------------------
                FormatContainer()
            Else
                'Empty all datasets
                '------------------
                dsEvent.Clear()
                dsPicture.Clear()

                'Load Data
                '---------
                LoadEvents()
                LoadPictures()
            End If
            nCurrentCli = openclikey

        Else
            'Restablish the SQL Transactions
            '-------------------------------
            StartEventTransaction()
            StartPictureTransaction()
            'just redisplay the CliScres container
            '-------------------------------------
        End If

    End Sub 'ActionOnEventLog_Load

    Private Sub FormatContainer()

        With oEventLog

            .GSel1.HasOptions = True
            .GSel1.HasCustom = True
            .GSel2.HasOptions = False
            .GSel2.HasCustom = False

            .Visible = False
            'origHeight = .Height
            'origWidth = .Width
            '.origHeight = .ClientSize.Height
            '.origWidth = .ClientSize.Width
            '.Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            '.Width = PPSMainForm.ClientRectangle.Width
            '.Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            '.Left = 0
            'ResizeMe2(oEventLog)
            OrigPicBoxWidth = .PictureBox1.Width
            OrigPicBoxHeight = .PictureBox1.Height

            Dim formcap As String = "Event Log for "
            .Text = formcap + openfirst.Trim



            .GSel1.DataGrid.DataSource = dsEvent
            .GSel1.DataGrid.DataMember = "EventLog"
            Dim ts1 As New DataGridTableStyle
            ts1.PreferredRowHeight = 24
            ts1.MappingName = "EventLog"
            Dim myDataCol3 As New DataGridTextBoxColumn

            FormatGsel("EventLog", .GSel1)

            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Event"
                    .MappingName = "title"
                    .Width = 0.5 * oEventLog.GSel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                'ts1.GridColumnStyles.Add(New DataGridTimePickerColumn)
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Date of Event"
                    .MappingName = "notedate"
                    .Width = 0.17 * oEventLog.GSel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(2)
                    .HeaderText = "Writer"
                    .MappingName = "authlstfst"
                    .Width = 0.28 * oEventLog.GSel1.DataGrid.Width  '120
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol3)
                oEventLog.GSel1.DataGrid.TableStyles.Add(ts1)
            End With

            .GSel1.DataGrid.CaptionVisible = False
            '.gsel1.ginsert.Width = .Gsel1.DataGrid.Width * 0.2
            '.gsel1.ginsert.Left = .Gsel1.DataGrid.Left
            '.Gsel1.gEdit.Left = .gsel1.ginsert.Left + .gsel1.ginsert.Width
            '.Gsel1.gEdit.Width = .Gsel1.DataGrid.Width * 0.2
            '.Gsel1.gDelete.Width = .Gsel1.DataGrid.Width * 0.2
            '.Gsel1.gDelete.Left = .Gsel1.gEdit.Left + .Gsel1.gEdit.Width
            '.Gsel1.gOptions.Width = .Gsel1.DataGrid.Width * 0.2
            '.Gsel1.gCustom.Width = .Gsel1.DataGrid.Width * 0.2
            '.Gsel1.gOptions.Left = .Gsel1.gDelete.Left + .Gsel1.gDelete.Width
            '.Gsel1.gCustom.Left = .Gsel1.gOptions.Left + .Gsel1.gOptions.Width
            '.Gsel1.gOk.Width = .Gsel1.DataGrid.Width * 0.5
            '.Gsel1.gOk.Left = .Gsel1.DataGrid.Left
            '.Gsel1.gCancel.Width = .Gsel1.DataGrid.Width * 0.5
            '.Gsel1.gCancel.Left = .Gsel1.gOk.Left + .Gsel1.gOk.Width
            '.Gsel1.gOk.Visible = False
            '.Gsel1.gCancel.Visible = False

            AllStaffTable.Columns.Add("StaffName")
            AllStaffTable.Columns.Add("StaffKey")
            Dim r As Integer
            For r = 0 To allStaff.GetUpperBound(0)
                AllStaffTable.Rows.Add(New Object() {allStaff(r).StaffName, allStaff(r).StaffKey})
            Next
            .WriterCombo.DataSource = AllStaffTable
            .WriterCombo.DisplayMember = "StaffName"
            .WriterCombo.ValueMember = "StaffKey"

            .Text1.DataBindings.Add("Text", dsEvent, "EventLog.title") '	0.  title, 
            .EventDate.DataBindings.Add("Value", dsEvent, "EventLog.notedate") '	1.  notedate, 
            '	2.  rtrim(staff.llast)+', '+rtrim(staff.ffirst) as authlstfst, 
            .CatCombo.DataBindings.Add("Text", dsEvent, "EventLog.category") '	3.  category, 
            .CatCombo.DataSource = allcats
            .DiscCombo.DataBindings.Add("Text", dsEvent, "EventLog.discipline") '	4.  discipline, 
            .DiscCombo.DataSource = alldisc
            .TimeIn.DataBindings.Add("Value", dsEvent, "EventLog.t_time") '	5.  t_time, 
            '	6.  rtrim(staff.ffirst)+' '+rtrim(staff.llast) as authfull, 
            .Edit1.DataBindings.Add("Text", dsEvent, "Eventlog.ddescribe") '	7.  ddescribe, 
            '	8.  auth_key,
            .EntryMade.DataBindings.Add("Value", dsEvent, "EventLog.entrymade") '	9.  entrymade, 
            '	10. positionn, 
            '	11. client_key, 
            '	12. eventlog.timestamp_column, 
            .TimeOut.DataBindings.Add("Value", dsEvent, "EventLog.t_time_out") '	13. t_time_out, 
            .HTextBox4.DataBindings.Add("Text", dsEvent, "EventLog.units") '	14. units, 
            '	15. eventlog_key 

            .GSel2.DataGrid.DataSource = dsPicture
            .GSel2.DataGrid.DataMember = "Picture"

            Dim ts2 As New DataGridTableStyle
            ts2.PreferredRowHeight = 24
            ts2.MappingName = "Picture"
            Dim myDataCol4 As New DataGridTextBoxColumn

            FormatGsel("Picture", .GSel2)

            With ts2.GridColumnStyles
                'ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                .Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Picture Description (50 Chars)"
                    .MappingName = "description"
                    .Width = 0.91 * oEventLog.GSel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(myDataCol4)
                oEventLog.GSel2.DataGrid.TableStyles.Add(ts2)
            End With

            Dim ms As New MemoryStream
            Dim dex As Integer = 0
            If .GSel2.DataGrid.CurrentRowIndex >= 0 Then
                dex = .GSel2.DataGrid.CurrentRowIndex
            Else
                If dsPicture.Tables(0).Rows.Count > 0 Then
                    dex = 0
                Else
                    dex = -1
                End If
            End If
            If dex >= 0 Then
                ms.Write(dsPicture.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(0), 0, dsPicture.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(0).length)
                Dim imager As New Bitmap(ms)
                ms.Close()
                .PictureBox1.Width = OrigPicBoxWidth
                .PictureBox1.Height = OrigPicBoxHeight
                Dim ImageAspect As Double
                Dim BoxAspect As Double
                ImageAspect = (imager.PhysicalDimension.Height / imager.PhysicalDimension.Width)
                BoxAspect = (.PictureBox1.Height / .PictureBox1.Width)
                If ImageAspect > BoxAspect Then
                    .PictureBox1.Width = .PictureBox1.Width * BoxAspect / ImageAspect
                Else
                    .PictureBox1.Height = .PictureBox1.Height * ImageAspect / BoxAspect
                End If
                .PictureBox1.Image = imager
            Else
                .PictureBox1.Image = Nothing
            End If

            .GSel2.DataGrid.CaptionVisible = False
            '.Gsel2.gInsert.Width = .Gsel2.DataGrid.Width * 0.33
            '.Gsel2.gEdit.Left = .Gsel2.gInsert.Left + .Gsel2.gInsert.Width
            '.Gsel2.gEdit.Width = .Gsel2.DataGrid.Width * 0.33
            '.Gsel2.gDelete.Width = .Gsel2.DataGrid.Width * 0.33
            '.Gsel2.gDelete.Left = .Gsel2.gEdit.Left + .Gsel2.gEdit.Width
            '.Gsel2.gOk.Width = .Gsel2.DataGrid.Width * 0.5
            '.Gsel2.gOk.Left = .Gsel2.DataGrid.Left
            '.Gsel2.gCancel.Width = .Gsel2.DataGrid.Width * 0.5
            '.Gsel2.gCancel.Left = .Gsel2.gOk.Left + .Gsel2.gOk.Width
            '.Gsel2.gOk.Visible = False
            '.Gsel2.gCancel.Visible = False

            .GSel2.gInsert.Enabled = permitted("Pictures", "Insert")
            .GSel2.gEdit.Enabled = permitted("Pictures", "Update") And dsPicture.Tables(0).Rows.Count > 0
            .GSel2.gDelete.Enabled = permitted("Pictures", "Delete") And dsPicture.Tables(0).Rows.Count > 0

            enabler(False)

            .Label8.Visible = False
            .Label10.Visible = False
            .TimeOut.Visible = False
            .HTextBox4.Visible = False
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
        End With 'oEventLog

    End Sub

    Private Sub StartEventTransaction()
        GetEventConnection()
        EventTrans = EventConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        EventCmd.Transaction = EventTrans
        EventTransCommitted = False

    End Sub
    Private Sub LoadEvents()

        If EventTransCommitted Then
            StartEventTransaction()
        End If
        Dim tq As String = ""
        '	0.  title, 
        '	1.  notedate, 
        '	2.  rtrim(staff.llast)+', '+rtrim(staff.ffirst) as authlstfst, 
        '	3.  category, 
        '	4.  discipline, 
        '	5.  t_time, 
        '	6.  rtrim(staff.ffirst)+' '+rtrim(staff.llast) as authfull, 
        '	7.  ddescribe, 
        '	8.  auth_key,
        '	9.  entrymade, 
        '	10. positionn, 
        '	11. client_key, 
        '	12. eventlog.timestamp_column, 
        '	13. t_time_out, 
        '	14. units, 
        '	15. eventlog_key 
        'tq = "select title, notedate, rtrim(staff.llast)+', '+rtrim(staff.ffirst) as authlstfst, category, discipline, t_time, rtrim(staff.ffirst)+' '+rtrim(staff.llast) as authfull, ddescribe, auth_key, "
        'tq = tq + "entrymade, positionn, client_key, eventlog.timestamp_column, t_time_out, units, eventlog_key from eventlog left outer join staff on staff.staff_key=eventlog.auth_key where client_key =" + openclikey.ToString.Trim + " order by notedate desc"

        tq = "select title, notedate, rtrim(staff.llast)+', '+rtrim(staff.ffirst) as authlstfst, category, discipline, t_time, rtrim(staff.ffirst)+' '+rtrim(staff.llast) as authfull, ddescribe, auth_key, entrymade, positionn, client_key, "
        tq = tq + "eventlog.timestamp_column, t_time_out, units, eventlog_key from eventlog left outer join staff on staff.staff_key=eventlog.auth_key where eventlog.client_key =" + openclikey.ToString.Trim + " " + viewq + " order by notedate desc"

        'this.dontpostcol(2)=.t.
        'this.dontpostcol(6)=.t.
        'this.dontpostcol(8)=.t.
        'this.dontpostcol(10)=.t.
        'this.dontpostcol(11)=.t.
        'this.dontpostcol(12)=.t.
        Try
            EventCmd.CommandText = tq
            daEvent.SelectCommand = EventCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daEvent)
            daEvent.Fill(dsEvent, "EventLog")
            Try
                daEvent.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                '?, ?, ?, ?, ?, ?, ?, ?, ?, ?
                tq = "INSERT INTO SCHEDULE ( TITLE, NOTEDATE, CATEGORY, DISCIPLINE, T_TIME, DDESCRIBE, ENTRYMADE, T_TIME_OUT, UNITS, EVENTLOG_KEY )"
                tq = "VALUES ( ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"
                daEvent.InsertCommand = New OdbcCommand(tq, EventConnection)
                '	0.  TITLE, 
                daEvent.InsertCommand.Parameters.Add("@TITLE", OdbcType.Char)
                daEvent.InsertCommand.Parameters(0).SourceColumn = "TITLE"
                '	1.  NOTEDATE, 
                daEvent.InsertCommand.Parameters.Add("@NOTEDATE", OdbcType.DateTime)
                daEvent.InsertCommand.Parameters(1).SourceColumn = "NOTEDATE"
                '	3.  CATEGORY, 
                daEvent.InsertCommand.Parameters.Add("@CATEGORY", OdbcType.Char)
                daEvent.InsertCommand.Parameters(2).SourceColumn = "CATEGORY"
                '	4.  DISCIPLINE, 
                daEvent.InsertCommand.Parameters.Add("@DISCIPLINE", OdbcType.Char)
                daEvent.InsertCommand.Parameters(3).SourceColumn = "DISCIPLINE"
                '	5.  T_TIME, 
                daEvent.InsertCommand.Parameters.Add("@T_TIME", OdbcType.SmallDateTime)
                daEvent.InsertCommand.Parameters(4).SourceColumn = "T_TIME"
                '	7.  DDESCRIBE, 
                daEvent.InsertCommand.Parameters.Add("@DDESCRIBE", OdbcType.Text)
                daEvent.InsertCommand.Parameters(5).SourceColumn = "DDESCRIBE"
                '	9.  ENTRYMADE, 
                daEvent.InsertCommand.Parameters.Add("@ENTRYMADE", OdbcType.DateTime)
                daEvent.InsertCommand.Parameters(6).SourceColumn = "ENTRYMADE"
                '	13. T_TIME_OUT, 
                daEvent.InsertCommand.Parameters.Add("@T_TIME_OUT", OdbcType.SmallDateTime)
                daEvent.InsertCommand.Parameters(7).SourceColumn = "T_TIME_OUT"
                '	14. UNITS, 
                daEvent.InsertCommand.Parameters.Add("@UNITS", OdbcType.Int)
                daEvent.InsertCommand.Parameters(8).SourceColumn = "UNITS"
                '	15. EVENTLOG_KEY                 
                daEvent.InsertCommand.Parameters.Add("@EVENTLOG_KEY", OdbcType.Int)
                daEvent.InsertCommand.Parameters(9).SourceColumn = "EVENTLOG_KEY"
                daEvent.InsertCommand.Transaction = EventTrans
            End Try
            Try
                daEvent.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "UPDATE EVENTLOG SET TITLE = ?,NOTEDATE = ?,CATEGORY = ?,DISCIPLINE = ?,T_TIME = ?,DDESCRIBE = ?,ENTRYMADE = ?,T_TIME_OUT = ?,UNITS = ? "
                tq = tq + "WHERE  EVENTLOG_KEY  = ?"

                daEvent.UpdateCommand = New OdbcCommand(tq, EventConnection)
                '	0.  TITLE, 
                daEvent.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                daEvent.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                '	1.  NOTEDATE, 
                daEvent.UpdateCommand.Parameters.Add("@NOTEDATE", OdbcType.DateTime)
                daEvent.UpdateCommand.Parameters(1).SourceColumn = "NOTEDATE"
                '	3.  CATEGORY, 
                daEvent.UpdateCommand.Parameters.Add("@CATEGORY", OdbcType.Char)
                daEvent.UpdateCommand.Parameters(2).SourceColumn = "CATEGORY"
                '	4.  DISCIPLINE, 
                daEvent.UpdateCommand.Parameters.Add("@DISCIPLINE", OdbcType.Char)
                daEvent.UpdateCommand.Parameters(3).SourceColumn = "DISCIPLINE"
                '	5.  T_TIME, 
                daEvent.UpdateCommand.Parameters.Add("@T_TIME", OdbcType.SmallDateTime)
                daEvent.UpdateCommand.Parameters(4).SourceColumn = "T_TIME"
                '	7.  DDESCRIBE, 
                daEvent.UpdateCommand.Parameters.Add("@DDESCRIBE", OdbcType.Text)
                daEvent.UpdateCommand.Parameters(5).SourceColumn = "DDESCRIBE"
                '	9.  ENTRYMADE, 
                daEvent.UpdateCommand.Parameters.Add("@ENTRYMADE", OdbcType.DateTime)
                daEvent.UpdateCommand.Parameters(6).SourceColumn = "ENTRYMADE"
                '	13. T_TIME_OUT, 
                daEvent.UpdateCommand.Parameters.Add("@T_TIME_OUT", OdbcType.SmallDateTime)
                daEvent.UpdateCommand.Parameters(7).SourceColumn = "T_TIME_OUT"
                '	14. UNITS, 
                daEvent.UpdateCommand.Parameters.Add("@UNITS", OdbcType.Int)
                daEvent.UpdateCommand.Parameters(8).SourceColumn = "UNITS"
                '	15. EVENTLOG_KEY                 
                daEvent.UpdateCommand.Parameters.Add("@EVENTLOG_KEY", OdbcType.Int)
                daEvent.UpdateCommand.Parameters(9).SourceColumn = "EVENTLOG_KEY"
                daEvent.UpdateCommand.Transaction = daEvent.InsertCommand.Transaction

            End Try
            Try
                daEvent.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daEvent.DeleteCommand = New OdbcCommand("DELETE EVENTLOG WHERE EVENTLOG_KEY = ?", EventConnection)
                daEvent.DeleteCommand.Parameters.Add("@EVENTLOG_KEY", OdbcType.Int)
                daEvent.DeleteCommand.Parameters(0).Value = "EVENTLOG_KEY"
                daEvent.DeleteCommand.Transaction = daEvent.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Eventlog table for Client_key = " & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select EventLog")
        End Try

        With oEventLog
            If dsEvent.Tables(0).Rows(IIf(.Gsel1.DataGrid.CurrentRowIndex < 0, _
                                          0, _
                                          .Gsel1.DataGrid.CurrentRowIndex))(8) _
                                = userstafky And permitted("EVENTLOG", "UPDATE") Then '.dataray[.list.listindex,9]=userstafky .and. permitted("EVENTLOG","UPDATE")
                .Gsel1.gEdit.Enabled = True
            Else
                .Gsel1.gEdit.Enabled = False
            End If
            If dsEvent.Tables(0).Rows(IIf(.Gsel1.DataGrid.CurrentRowIndex < 0, _
                                          0, _
                                          .Gsel1.DataGrid.CurrentRowIndex))(8) _
                                = userstafky And permitted("EVENTLOG", "DELETE") Then '.dataray[.list.listindex,9]=userstafky .and. permitted("EVENTLOG","DELETE")
                .Gsel1.gDelete.Enabled = True
            Else
                .Gsel1.gDelete.Enabled = False
            End If
        End With 'oEventLog

        'If "arcstjohn" = lower(customcode) Then
        '   if ("Supported Living"=trim(.gsel1.dataray[.gsel1.list.listindex,5])) .or. ("Supported Employment"=trim(.gsel1.dataray[.gsel1.list.listindex,5])) .or. ("Non Residential Support Services"=trim(.gsel1.dataray[.gsel1.list.listindex,5])) .or. ;
        '      ("Personal Care Assistant"=trim(.gsel1.dataray[.gsel1.list.listindex,5])) .or. ("Behavior Services"=trim(.gsel1.dataray[.gsel1.list.listindex,5])) .or. ;
        '      ("Behavior Services Assistant"=trim(.gsel1.dataray[.gsel1.list.listindex,5])) .or. ("ADM- Mental Health"=trim(.gsel1.dataray[.gsel1.list.listindex,5])) .or. ("Residential Habilitation"=trim(.gsel1.dataray[.gsel1.list.listindex,5]))
        '       .label6.caption = "Time In"
        '       .label12.visible=.t.
        '       .label13.visible=.t.
        '       .text3.visible=.t.
        '       .text7.visible=.t.
        '       .text3.enabled=.f.
        '       .text7.enabled=.f.
        '   Else
        '       .label6.caption = "Time"
        '       .label12.visible=.f.
        '       .label13.visible=.f.
        '       .text3.visible=.f.
        '       .text7.visible=.f.
        '       .text3.enabled=.f.
        '       .text7.enabled=.f.
        '   End If
        'endif


    End Sub
    Private Sub StartPictureTransaction()
        GetPictureConnection()
        PictureTrans = PictureConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        PictureCmd.Transaction = PictureTrans
        PictureTransCommitted = False

    End Sub
    Private Sub LoadPictures()

        If PictureTransCommitted Then
            StartPictureTransaction()
        End If
        Dim tq As String = ""
        tq = "select picture,description,eventlog_key,picture_key from pictures where eventlog_key="
        If oEventLog.Gsel1.DataGrid.CurrentRowIndex < 0 Then
            If dsEvent.Tables(0).Rows.Count > 0 Then
                tq = tq + dsEvent.Tables(0).Rows(0)(15).ToString.Trim
            Else
                tq = tq + "0"
            End If
        Else
            tq = tq + dsEvent.Tables(0).Rows(oEventLog.Gsel1.DataGrid.CurrentRowIndex)(15).ToString.Trim
        End If
        Try
            PictureCmd.CommandText = tq
            daPicture.SelectCommand = PictureCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daPicture)
            daPicture.Fill(dsPicture, "Picture")
            daPicture.InsertCommand = cb.GetInsertCommand()
            daPicture.UpdateCommand = cb.GetUpdateCommand()
            daPicture.DeleteCommand = cb.GetDeleteCommand()
        Catch ex As Exception
            Dim keystr As String = ""
            If oEventLog.Gsel1.DataGrid.CurrentRowIndex < 0 Then
                keystr = "0"
            Else
                keystr = dsEvent.Tables(0).Rows(oEventLog.Gsel1.DataGrid.CurrentRowIndex)(15).ToString.Trim
            End If
            MsgBox("Error: Unable to access Pictures table for EventLog_key = " & keystr & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Pictures")
        End Try
    End Sub
    Private Function GetPictureConnection()
        Try
            PictureConnection.Open()
            PictureCmd = PictureConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return PictureConnection

    End Function
    Private Function GetEventConnection()
        Try
            EventConnection.Open()
            EventCmd = EventConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return EventConnection

    End Function

    Private Sub PerformLogicBindings()

        With oEventLog
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel1_DataGrid_CurrentCellChanged
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_gOk_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel1.gOptions.Click, AddressOf ActionOn_Gsel1_Options_Click
            AddHandler .GSel1.gCustom.Click, AddressOf ActionOn_Gsel1_Custom_Click
            AddHandler .EventDate.Validating, AddressOf ActionOn_EventDate_Validating
            AddHandler .DiscCombo.SelectedIndexChanged, AddressOf ActionOn_DiscCombo_SelectedIndexChanged
            AddHandler .TimeOut.LostFocus, AddressOf ActionOn_TimeOut_LostFocus
            AddHandler .GSel2.gInsert.Click, AddressOf ActionOn_Gsel2_Insert_Click
            AddHandler .GSel2.gEdit.Click, AddressOf ActionOn_Gsel2_Edit_Click
            AddHandler .GSel2.gDelete.Click, AddressOf ActionOn_Gsel2_Delete_Click
            AddHandler .GSel2.gOK.Click, AddressOf ActionOn_Gsel2_Ok_Click
            AddHandler .GSel2.gCancel.Click, AddressOf ActionOn_Gsel2_Cancel_Click
            AddHandler .GSel2.DataGrid.Navigate, AddressOf ActionOn_Gsel2_DataGrid_Navigate
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .GSel2.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel2_DataGrid_CurrentCellChanged
            AddHandler .Text1.GotFocus, AddressOf ActionOn_Text1_GotFocus
            AddHandler .Edit1.GotFocus, AddressOf ActionOn_Edit1_GotFocus
            AddHandler .EventDate.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .DiscCombo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .EventDate.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .TimeOut.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCustom.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .WriterCombo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CatCombo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .TimeIn.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .EntryMade.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .PictureBox1.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oEventLog
    End Sub

    Friend Sub ActionOn_Gsel1_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oEventLog
            If dsEvent.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(8) = userstafky And permitted("EVENTLOG", "UPDATE") Then '.dataray[.list.listindex,9]=userstafky .and. permitted("EVENTLOG","UPDATE")
                .GSel1.gEdit.Enabled = True
            Else
                .GSel1.gEdit.Enabled = False
            End If
            If dsEvent.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(8) = userstafky And permitted("EVENTLOG", "DELETE") Then '.dataray[.list.listindex,9]=userstafky .and. permitted("EVENTLOG","DELETE")
                .GSel1.gDelete.Enabled = True
            Else
                .GSel1.gDelete.Enabled = False
            End If
            .BindingContext(dsPicture.Tables(0)).EndCurrentEdit()
            daPicture.Update(dsPicture.Tables(0))
            dsPicture.Clear()
            LoadPictures()
            Dim ms As New MemoryStream
            Dim dex As Integer = 0
            If .GSel2.DataGrid.CurrentRowIndex >= 0 Then
                dex = .GSel2.DataGrid.CurrentRowIndex
            Else
                If dsPicture.Tables(0).Rows.Count > 0 Then
                    dex = 0
                Else
                    dex = -1
                End If
            End If
            If dex >= 0 Then
                ms.Write(dsPicture.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(0), 0, dsPicture.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(0).length)
                Dim imager As New Bitmap(ms)
                ms.Close()
                .PictureBox1.Width = OrigPicBoxWidth
                .PictureBox1.Height = OrigPicBoxHeight
                Dim ImageAspect As Double
                Dim BoxAspect As Double
                ImageAspect = (imager.PhysicalDimension.Height / imager.PhysicalDimension.Width)
                BoxAspect = (.PictureBox1.Height / .PictureBox1.Width)
                If ImageAspect > BoxAspect Then
                    .PictureBox1.Width = .PictureBox1.Width * BoxAspect / ImageAspect
                Else
                    .PictureBox1.Height = .PictureBox1.Height * ImageAspect / BoxAspect
                End If
                .PictureBox1.Image = imager
            Else
                .PictureBox1.Image = Nothing
            End If
            .GSel2.gInsert.Enabled = permitted("Pictures", "Insert")
            .GSel2.gEdit.Enabled = permitted("Pictures", "Update") And dsPicture.Tables(0).Rows.Count > 0
            .GSel2.gDelete.Enabled = permitted("Pictures", "Delete") And dsPicture.Tables(0).Rows.Count > 0
        End With 'oEventLog

        'If "arcstjohn" = lower(customcode) Then
        '   if ("Supported Living"=trim(.gsel1.dataray[.gsel1.list.listindex,5])) .or. ("Supported Employment"=trim(.gsel1.dataray[.gsel1.list.listindex,5])) .or. ("Non Residential Support Services"=trim(.gsel1.dataray[.gsel1.list.listindex,5])) .or. ;
        '      ("Personal Care Assistant"=trim(.gsel1.dataray[.gsel1.list.listindex,5])) .or. ("Behavior Services"=trim(.gsel1.dataray[.gsel1.list.listindex,5])) .or. ;
        '      ("Behavior Services Assistant"=trim(.gsel1.dataray[.gsel1.list.listindex,5])) .or. ("ADM- Mental Health"=trim(.gsel1.dataray[.gsel1.list.listindex,5])) .or. ("Residential Habilitation"=trim(.gsel1.dataray[.gsel1.list.listindex,5]))
        '       .label6.caption = "Time In"
        '       .label12.visible=.t.
        '       .label13.visible=.t.
        '       .text3.visible=.t.
        '       .text7.visible=.t.
        '       .text3.enabled=.f.
        '       .text7.enabled=.f.
        '   Else
        '       .label6.caption = "Time"
        '       .label12.visible=.f.
        '       .label13.visible=.f.
        '       .text3.visible=.f.
        '       .text7.visible=.f.
        '       .text3.enabled=.f.
        '       .text7.enabled=.f.
        '   End If
        'endif


    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Friend Sub ActionOn_Gsel1_gOk_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oEventLog
            If "" <> .Text1.Text.Trim Then
                Dim ttitle As String = dsEvent.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(0).trim 'Trim(Thisform.gsel1.dataray[thisform.gsel1.list.listindex,1])
                dsEvent.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                daEvent.Update(dsEvent.Tables(0))
                If dsEvent.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(8) = userstafky And permitted("EVENTLOG", "UPDATE") Then '.dataray[.list.listindex,9]=userstafky .and. permitted("EVENTLOG","UPDATE")
                    .GSel1.gEdit.Enabled = True
                Else
                    .GSel1.gEdit.Enabled = False
                End If
                If dsEvent.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(8) = userstafky And permitted("EVENTLOG", "DELETE") Then '.dataray[.list.listindex,9]=userstafky .and. permitted("EVENTLOG","DELETE")
                    .GSel1.gDelete.Enabled = True
                Else
                    .GSel1.gDelete.Enabled = False
                End If
                enabler(False)
                .gsel1.ginsert.Visible = True
                .Gsel1.gEdit.Visible = True
                .Gsel1.gDelete.Visible = True
                .Gsel1.gCustom.Visible = True
                .Gsel1.gOptions.Visible = True
                .Gsel1.gOk.Visible = False
                .Gsel1.gCancel.Visible = False
                .GSel1.DataGrid.ReadOnly = True
                .GSel1.DataGrid.AllowNavigation = True
                .GSel1.DataGrid.Enabled = True
                .Gsel2.DataGrid.ReadOnly = True
                .Gsel2.DataGrid.AllowNavigation = True
                .Gsel2.DataGrid.Enabled = True
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("The title for this event must be filled out" + Chr(13) + "in order to insert this record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon insert.", MsgBoxStyle.Information + MsgBoxStyle.OkCancel)
                If usersaid = MsgBoxResult.Cancel Then
                    ActionOn_Gsel1_Cancel_Click(sender, e)
                Else
                    .Text1.Focus()
                End If
            End If
        End With 'oEventLog

    End Sub 'ActionOn_g1Ok_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oEventLog
            .BindingContext(dsEvent.Tables(0)).CancelCurrentEdit()
            dsEvent.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsEvent.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsEvent.Tables(0)).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gDelete.Visible = True
            .GSel1.gCustom.Visible = True
            .GSel1.gOptions.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            enabler(False)
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
        End With 'oEventLog

    End Sub 'ActionOn_g1Cancel_Click

    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        inedit = 0
        With oEventLog
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            .GSel1.DataGrid.ReadOnly = False
            Try
                .BindingContext(dsEvent.Tables(0)).EndCurrentEdit()
                .BindingContext(dsEvent.Tables(0)).Position = .BindingContext(dsEvent.Tables(0)).Count - 1
                .BindingContext(dsEvent.Tables(0)).AddNew()
                .BindingContext(dsEvent.Tables(0)).Position = .BindingContext(dsEvent.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsEvent.Tables(0)).Position
                dsEvent.Tables(0).Rows(NewRowDex)(0) = "" '	0.  title, 
                dsEvent.Tables(0).Rows(NewRowDex)(1) = #1/1/1900#  'DirectCast(Now.Month.ToString.Trim + "/" + Now.Day.ToString.Trim + "/" + Now.Year.ToString.Trim, Date)   '	1.  notedate, 
                dsEvent.Tables(0).Rows(NewRowDex)(2) = userlast.Trim + ", " + userfirst.Trim  '	2.  rtrim(staff.llast)+', '+rtrim(staff.ffirst) as authlstfst, 
                dsEvent.Tables(0).Rows(NewRowDex)(3) = "" '	3.  category, 
                dsEvent.Tables(0).Rows(NewRowDex)(4) = "" '	4.  discipline, 
                dsEvent.Tables(0).Rows(NewRowDex)(5) = Now '	5.  t_time, 
                dsEvent.Tables(0).Rows(NewRowDex)(6) = "" '	6.  rtrim(staff.ffirst)+' '+rtrim(staff.llast) as authfull, 
                dsEvent.Tables(0).Rows(NewRowDex)(7) = "" '	7.  ddescribe, 
                dsEvent.Tables(0).Rows(NewRowDex)(8) = userstafky '	8.  auth_key,
                dsEvent.Tables(0).Rows(NewRowDex)(9) = Now '	9.  entrymade, 
                dsEvent.Tables(0).Rows(NewRowDex)(10) = "" '	10. positionn, 
                dsEvent.Tables(0).Rows(NewRowDex)(11) = openclikey '	11. client_key, 
                dsEvent.Tables(0).Rows(NewRowDex)(12) = Now '	12. eventlog.timestamp_column, 
                dsEvent.Tables(0).Rows(NewRowDex)(13) = Now '	13. t_time_out, 
                dsEvent.Tables(0).Rows(NewRowDex)(14) = 0 '	14. units, 
                dsEvent.Tables(0).Rows(NewRowDex)(15) = GetaKey("EventLog") '	15. eventlog_key 
                .GSel1.DataGrid.Refresh()
                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsEvent.Tables("EventLog")).Count - 1
                'Me.Gsel1.DataGrid.CurrentRowIndex = Me.BindingContext(dsGoals.Tables("Goals")).Count - 1
                .Refresh()
                dsEvent.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(15) = GetaKey("EventLog")
                .Text1.Focus()
            Catch ex As Exception

            End Try
            Dim z As Integer
            z = 0
            Dim StaffRow As DataRow
            For Each StaffRow In AllStaffTable.Rows
                If StaffRow("StaffKey") = userstafky Then
                    .WriterCombo.SelectedIndex = z '.Parent.text4.value = Trim(userfirst) + " " + Trim(userlast)
                    Exit For
                End If
                z = z + 1
            Next
            enabler(True)
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gDelete.Visible = False
            .GSel1.gCustom.Visible = False
            .GSel1.gOptions.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oEventLog

    End Sub 'ActionOn_g1Insert_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oEventLog
            dsEvent.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            enabler(True)
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.Enabled = False
            inedit = 1
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gDelete.Visible = False
            .GSel1.gCustom.Visible = False
            .GSel1.gOptions.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oEventLog

    End Sub 'ActionOn_g1Edit_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        oEventLog.BindingContext(dsEvent.Tables(0)).RemoveAt(oEventLog.GSel1.DataGrid.CurrentRowIndex)
        dsEvent.Tables(0).Rows(oEventLog.GSel1.DataGrid.CurrentRowIndex).EndEdit()
        daEvent.Update(dsEvent.Tables(0))

    End Sub 'ActionOn_g1Delete_Click
    Private Sub enabler(ByVal param As Boolean)
        With oEventLog
            .Text1.Enabled = param
            .WriterCombo.Enabled = param
            .DiscCombo.Enabled = param
            .EventDate.Enabled = param
            .TimeIn.Enabled = param
            .TimeOut.Enabled = param
            .EntryMade.Enabled = param
            .CatCombo.Enabled = param
            .HTextBox4.Enabled = param
            .Edit1.ReadOnly = Not param
            If .Edit1.ReadOnly Then
                .Edit1.BackColor = DisabledBackColor
                .Edit1.ForeColor = DisabledForeColor
            Else
                .Edit1.BackColor = ActiveBackColor
                .Edit1.ForeColor = ActiveForeColor
            End If
            .Gsel2.DataGrid.Enabled = Not param
        End With 'oEventLog

    End Sub

    Friend Sub ActionOn_Gsel1_Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        'Dim viewcancel As Boolean = False
        'do form eventview
        viewq = ""
        Dim EventViewForm As New EventView
        EventViewForm.ShowDialog()
        EventViewForm.Dispose()
        EventViewForm = Nothing

        With oEventLog
            If Not viewcancel Then
                '            FormApply_Click()
                .BindingContext(dsEvent.Tables(0)).EndCurrentEdit()
                daEvent.Update(dsEvent.Tables(0))

                If "" <> author_clause Then
                    viewq = viewq + " AND " + author_clause
                End If
                If "" <> category_clause Then
                    viewq = viewq + " AND " + category_clause
                End If
                If "" <> discipline_clause Then
                    viewq = viewq + " AND " + discipline_clause
                End If
                If "" <> date_clause Then
                    viewq = viewq + " AND " + date_clause
                End If
                dsEvent.Clear()
                .GSel1.DataGrid.ReadOnly = False
                LoadEvents()
                .GSel1.DataGrid.ReadOnly = True
                'Dim cm As CurrencyManager = DirectCast(Me.BindingContext(DataGrid1.DataSource, DataGrid1.DataMember), CurrencyManager)
                'cm.Refresh()
                'Me.Gsel1.DataGrid.Refresh()
                dsPicture.Clear()
                .GSel2.DataGrid.ReadOnly = False
                LoadPictures()
                .GSel2.DataGrid.ReadOnly = True
                'Dim cm2 As CurrencyManager = DirectCast(Me.BindingContext(DataGrid2.DataSource, DataGrid2.DataMember), CurrencyManager)
                'cm2.Refresh()
                'Me.Gsel2.DataGrid.Refresh()
                'this.Parent.list.ListIndex = min(this.Parent.list.ListIndex, this.Parent.rowcount)
                'if this.Parent.list.ListIndex=0 .and. this.Parent.rowcount>0
                '   this.Parent.list.ListIndex = 1
                'End If
                Dim dex As Integer = -1
                If .GSel2.DataGrid.CurrentRowIndex >= 0 Then
                    dex = .GSel2.DataGrid.CurrentRowIndex
                Else
                    If dsPicture.Tables(0).Rows.Count > 0 Then
                        dex = 0
                    End If 'dsPicture.Tables(0).Rows.Count > 0
                End If '.Gsel2.DataGrid.CurrentRowIndex >= 0
                If dex >= 0 Then
                    Dim ms As New MemoryStream
                    ms.Write(dsPicture.Tables(0).Rows(dex)(0), 0, dsPicture.Tables(0).Rows(dex)(0).length)
                    Dim imager As New Bitmap(ms)
                    .PictureBox1.Width = OrigPicBoxWidth
                    .PictureBox1.Height = OrigPicBoxHeight
                    ms.Close()
                    Dim ImageAspect As Double
                    Dim BoxAspect As Double
                    ImageAspect = (imager.PhysicalDimension.Height / imager.PhysicalDimension.Width)
                    BoxAspect = (.PictureBox1.Height / .PictureBox1.Width)
                    If ImageAspect > BoxAspect Then
                        .PictureBox1.Width = .PictureBox1.Width * BoxAspect / ImageAspect
                    Else
                        .PictureBox1.Height = .PictureBox1.Height * ImageAspect / BoxAspect
                    End If
                    .PictureBox1.Image = imager
                Else
                    .PictureBox1.Image = Nothing
                End If 'dex >= 0
            End If 'Not viewcancel Then
        End With 'oEventLog

    End Sub 'ActionOn_g1Options_Click

    Friend Sub ActionOn_Gsel1_Custom_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        '        thisform.FormApply.Click()
        'do getconn
        '            oPpsrepo = CreateObject("ADODB.Recordset")
        '            oPpsrepo.ActiveConnection = oConnection
        '            ppsrepoquery = "SELECT REPONAME, PPSREP_KEY FROM PPSREPO WHERE PROC2DO = 'EVENTLOG'"
        '            oPpsrepo.Open(ppsrepoquery, , 1, 3)
        '            reponam = oPPSRepo.fields("reponame").value
        '            repo2do = oPPSRepo.fields("ppsrep_key").value
        '            oPpsrepo.Close()
        '            oPpsrepo = ""
        'do dropconn
        '                viewq = "EVENTLOG.CLIENT_KEY =" + LTrim(Str(openclikey))
        '                If "" <> thisform.author_clause Then
        '                    viewq = viewq + " AND " + thisform.author_clause
        '                End If
        '                If "" <> thisform.category_clause Then
        '                    viewq = viewq + " AND " + thisform.category_clause
        '                End If
        '                If "" <> thisform.discipline_clause Then
        '                    viewq = viewq + " AND " + thisform.discipline_clause
        '                End If
        'thisform.visible=.f.
        'do form reportscreen3 with repo2do, reponam, viewq
        'thisform.visible=.t.
        MsgBox("A Report!  You must be plum Loco you thought that there was any chance of ReportScreen working at this time!", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Hey Guys!  This guy wants to run a report!!!")

    End Sub 'ActionOn_g1Custom_Click

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oEventLog.btnSpellChkr.Enabled = False

    End Sub

    Friend Sub ActionOn_EventDate_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        If oEventLog.EventDate.Value > Now Then
            MsgBox("Events cannot be submitted with a future date.  Date reset to Today.", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
            oEventLog.EventDate.Value = Now
        End If

    End Sub 'ActionOnEventDate_Validating

    Friend Sub ActionOn_DiscCombo_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        '        If "arcstjohn" = lower(customcode) Then
        '            With thisform
        '    do case
        '    case "Supported Living"=trim(this.value)
        '                    .combo1.pick_field = "SUPLIV.CATEGORY"
        '                    .Combo1.doinit()
        '                    .text1.value = "Progress Note"
        '                    .label6.caption = "Time In"
        '      .label12.visible=.t.
        '      .label13.visible=.t.
        '      .text3.visible=.t.
        '      .text7.visible=.t.
        '      .text3.enabled=.t.
        '      .text7.enabled=.t.
        '    case "Supported Employment"=trim(this.value)
        '                    .combo1.pick_field = "SUPEMP.CATEGORY"
        '                    .Combo1.doinit()
        '                    .text1.value = "Progress Note"
        '                    .label6.caption = "Time In"
        '      .label12.visible=.t.
        '      .label13.visible=.t.
        '      .text3.visible=.t.
        '      .text7.visible=.t.
        '      .text3.enabled=.t.
        '      .text7.enabled=.t.
        '    case "Non Residential Support Services"=trim(this.value)
        '                    .combo1.pick_field = "NONRESSUP.CATEGORY"
        '                    .Combo1.doinit()
        '                    .text1.value = "Progress Note"
        '                    .label6.caption = "Time In"
        '      .label12.visible=.t.
        '      .label13.visible=.t.
        '      .text3.visible=.t.
        '      .text7.visible=.t.
        '      .text3.enabled=.t.
        '      .text7.enabled=.t.
        '    case "Personal Care Assistant"=trim(this.value)
        '                    .combo1.pick_field = "CAREASSIST.CATEGORY"
        '                    .Combo1.doinit()
        '                    .text1.value = "Progress Note"
        '                    .label6.caption = "Time In"
        '      .label12.visible=.t.
        '      .label13.visible=.t.
        '      .text3.visible=.t.
        '      .text7.visible=.t.
        '      .text3.enabled=.t.
        '      .text7.enabled=.t.
        '    case "Behavior Services"=trim(this.value)
        '                    .combo1.pick_field = "BEHAVSERV.CATEGORY"
        '                    .Combo1.doinit()
        '                    .text1.value = "Progress Note"
        '                    .label6.caption = "Time In"
        '      .label12.visible=.t.
        '      .label13.visible=.t.
        '      .text3.visible=.t.
        '      .text7.visible=.t.
        '      .text3.enabled=.t.
        '      .text7.enabled=.t.
        '    case "Behavior Services Assistant"=trim(this.value)
        '                    .combo1.pick_field = "BEHAVASSIST.CATEGORY"
        '                    .Combo1.doinit()
        '                    .text1.value = "Progress Note"
        '                    .label6.caption = "Time In"
        '      .label12.visible=.t.
        '      .label13.visible=.t.
        '      .text3.visible=.t.
        '      .text7.visible=.t.
        '      .text3.enabled=.t.
        '      .text7.enabled=.t.
        '    case "ADM- Mental Health"=trim(this.value)
        '                    .combo1.pick_field = "ADMMH.CATEGORY"
        '                    .Combo1.doinit()
        '                    .text1.value = "Progress Note"
        '                    .label6.caption = "Time In"
        '      .label12.visible=.t.
        '      .label13.visible=.t.
        '      .text3.visible=.t.
        '      .text7.visible=.t.
        '      .text3.enabled=.t.
        '      .text7.enabled=.t.
        '    case "Residential Habilitation"=trim(this.value)
        '                    .combo1.pick_field = "RESHAB.CATEGORY"
        '                    .Combo1.doinit()
        '                    .text1.value = "Progress Note"
        '                    .label6.caption = "Time In"
        '      .label12.visible=.t.
        '      .label13.visible=.t.
        '      .text3.visible=.t.
        '      .text7.visible=.t.
        '      .text3.enabled=.t.
        '      .text7.enabled=.t.
        '                    otherwise()
        '                    If "EVENTLOG.CATEGORY" <> .combo1.pick_field Then
        '                        .combo1.pick_field = "EVENTLOG.CATEGORY"
        '                        .Combo1.doinit()
        '                        .label6.caption = "Time"
        '        .label12.visible=.f.
        '        .label13.visible=.f.
        '        .text3.visible=.f.
        '        .text7.visible=.f.
        '        .text3.enabled=.f.
        '        .text7.enabled=.f.
        '                    End If
        '                    endcase()
        '                    .Combo1.requery()
        '                    endwith()
        'endif

    End Sub 'ActionOnDiscCombo_SelectedIndexChanged

    Friend Sub ActionOn_TimeOut_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim start, endd As Integer

        With oEventLog
            start = (DatePart(DateInterval.Hour, .TimeIn.Value) * 60) + DatePart(DateInterval.Minute, .TimeIn.Value)
            endd = (DatePart(DateInterval.Hour, .TimeOut.Value) * 60) + DatePart(DateInterval.Minute, .TimeOut.Value)
            .HTextBox4.Text = Math.Floor((endd - start) / 15).ToString.Trim
        End With 'oEventLog

    End Sub 'ActionOnTimeOut_LostFocus

    Friend Sub ActionOn_Gsel2_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oEventLog
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gDelete.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
            Try
                .BindingContext(dsPicture.Tables(0)).EndCurrentEdit()
                .BindingContext(dsPicture.Tables(0)).Position = .BindingContext(dsPicture.Tables(0)).Count - 1
                .BindingContext(dsPicture.Tables(0)).AddNew()
                .BindingContext(dsPicture.Tables(0)).Position = .BindingContext(dsPicture.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsPicture.Tables(0)).Position
                dsPicture.Tables(0).Rows(NewRowDex)(0) = ""
                dsPicture.Tables(0).Rows(NewRowDex)(1) = ""
                dsPicture.Tables(0).Rows(NewRowDex)(2) = dsEvent.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(15)
                dsPicture.Tables(0).Rows(NewRowDex)(3) = GetaKey("Pictures")
                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsPicture.Tables(0)).Count - 1
                .GSel2.DataGrid.Refresh()
                .Refresh()
                'dsPicture.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(3) = GetaKey("Pictures")
            Catch ex As Exception

            End Try
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            Dim myStream As Stream
            Dim openFileDialog1 As New OpenFileDialog

            openFileDialog1.InitialDirectory = "c:\"
            openFileDialog1.Filter = "JPEG files (*.jpg)|*.jpg|GIF files (*.gif)|*.gif|All files (*.*)|*.*"


            'Dim DlgOpenFile As New OpenFileDialog
            'DlgOpenFile.ShowReadOnly = True
            Dim Fs As FileStream
            '0. picture,
            '1. description,
            '2. eventlog_key,
            '3. picture_key

            If openFileDialog1.ShowDialog() = DialogResult.OK Then

                Dim Path As String = openFileDialog1.FileName
                Dim pfInfo As New FileInfo(Path)
                Dim pfLength As Integer = pfInfo.Length
                Dim reader As New BinaryReader(New FileStream(Path, System.IO.FileMode.Open, _
                        System.IO.FileAccess.Read))
                dsPicture.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(0) = reader.ReadBytes(pfLength)
                Dim ms As New MemoryStream
                .PictureBox1.Width = OrigPicBoxWidth
                .PictureBox1.Height = OrigPicBoxHeight
                ms.Write(dsPicture.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(0), 0, dsPicture.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(0).length)
                Dim imager As New Bitmap(ms)
                ms.Close()
                Dim ImageAspect As Double
                Dim BoxAspect As Double
                ImageAspect = (imager.PhysicalDimension.Height / imager.PhysicalDimension.Width)
                BoxAspect = (.PictureBox1.Height / .PictureBox1.Width)
                If ImageAspect > BoxAspect Then
                    .PictureBox1.Width = .PictureBox1.Width * BoxAspect / ImageAspect
                Else
                    .PictureBox1.Height = .PictureBox1.Height * ImageAspect / BoxAspect
                End If
                .PictureBox1.Image = imager
            Else
                ActionOn_Gsel2_Cancel_Click(sender, e)
            End If
            .GSel2.DataGrid.Focus()
        End With 'oEventLog

    End Sub 'ActionOn_g2Insert_Click

    Friend Sub ActionOn_Gsel2_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oEventLog
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gDelete.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
        End With 'oEventLog
    End Sub 'ActionOn_g2Edit_Click

    Friend Sub ActionOn_Gsel2_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)


    End Sub 'ActionOn_g2Delete_Click

    Friend Sub ActionOn_Gsel2_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oEventLog
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gDelete.Visible = True
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
            dsPicture.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
            Try
                daPicture.Update(dsPicture.Tables(0))
            Catch ex As Exception
                MsgBox("Error!  Unable to store Picture! : " & ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
        End With 'oEventLog

    End Sub 'ActionOn_g2Ok_Click

    Friend Sub ActionOn_Gsel2_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oEventLog
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gDelete.Visible = True
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
            .BindingContext(dsPicture.Tables(0)).CancelCurrentEdit()
            dsPicture.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsPicture.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                If .GSel2.DataGrid.CurrentRowIndex >= 0 Then
                    .BindingContext(dsPicture.Tables(0)).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
                End If
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
        End With 'oEventLog

    End Sub 'ActionOn_g2Cancel_Click

    Friend Sub ActionOn_Gsel2_DataGrid_Navigate(ByVal sender As System.Object, ByVal ne As System.Windows.Forms.NavigateEventArgs)

        ''0. picture,
        ''1. description,
        ''2. eventlog_key,
        ''3. picture_key
        'Dim ms As New MemoryStream
        ''ms.Write(rowPicture("PICTURE"), 0, rowCli("PICTURE").Length)
        'ms.Write(dsPicture.Tables(0).Rows(Me.Gsel2.DataGrid.CurrentRowIndex)(0), 0, dsPicture.Tables(0).Rows(Me.Gsel2.DataGrid.CurrentRowIndex)(0).length)
        'Dim imager As New Bitmap(ms)
        'ms.Close()
        'Me.PictureBox1.Width = OrigPicBoxWidth
        'Me.PictureBox1.Height = OrigPicBoxHeight
        'Dim ImageAspect As Double
        'Dim BoxAspect As Double
        'ImageAspect = (imager.PhysicalDimension.Height / imager.PhysicalDimension.Width)
        'BoxAspect = (Me.PictureBox1.Height / Me.PictureBox1.Width)
        'If ImageAspect > BoxAspect Then
        '    Me.PictureBox1.Width = Me.PictureBox1.Width * BoxAspect / ImageAspect
        'Else
        '    Me.PictureBox1.Height = Me.PictureBox1.Height * ImageAspect / BoxAspect
        'End If
        'Me.PictureBox1.Image = imager
        ''Me.gCustom.Enabled = permitted("Clients", "UPDATE") And Not dsCli.Tables("Clients").Rows(Me.Gsel1.DataGrid.CurrentRowIndex)(4)

    End Sub 'ActionOnDataGrid2_Navigate

    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            oEventLog.BindingContext(dsEvent.Tables(0)).EndCurrentEdit()
            oEventLog.BindingContext(dsPicture.Tables(0)).EndCurrentEdit()
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            EventTrans.Commit()
            PictureTrans.Commit()
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsEvent.Clear()
        dsEvent.Dispose()
        dsEvent = Nothing
        daEvent.Dispose()
        daEvent = Nothing
        dsPicture.Clear()
        dsPicture.Dispose()
        dsPicture = Nothing
        daPicture.Dispose()
        daPicture = Nothing

    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Apply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oEventLog
            Try
                .BindingContext(dsEvent.Tables(0)).EndCurrentEdit()
                .BindingContext(dsPicture.Tables(0)).EndCurrentEdit()
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                EventTrans.Commit()
                PictureTrans.Commit()
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            If .GSel1.DataGrid.CurrentRowIndex >= 0 Then
                dsEvent.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()
            End If
            If .GSel2.DataGrid.CurrentRowIndex >= 0 Then
                dsPicture.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).AcceptChanges()
            End If
        End With 'oEventLog

        dropconn(EventConnection)
        dropconn(PictureConnection)
        EventTransCommitted = True
        PictureTransCommitted = True
        dsEvent.Clear()
        dsPicture.Clear()
        LoadEvents()
        LoadPictures()

    End Sub 'ActionOnApplyClick

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        EventTrans.Rollback()
        PictureTrans.Rollback()
        dsEvent.Clear()
        dsEvent.Dispose()
        dsEvent = Nothing
        daEvent.Dispose()
        daEvent = Nothing
        dsPicture.Clear()
        dsPicture.Dispose()
        dsPicture = Nothing
        daPicture.Dispose()
        daPicture = Nothing

    End Sub 'ActionOnCancelClick

    Friend Sub ActionOn_Gsel2_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        '0. picture,
        '1. description,
        '2. eventlog_key,
        '3. picture_key
        Dim ms As New MemoryStream
        'ms.Write(rowPicture("PICTURE"), 0, rowCli("PICTURE").Length)
        Dim dex As Integer = -1

        With oEventLog
            If .GSel2.DataGrid.CurrentRowIndex >= 0 Then
                dex = .GSel2.DataGrid.CurrentRowIndex
            Else
                If dsPicture.Tables(0).Rows.Count > 0 Then
                    dex = 0
                End If
            End If
            If dex >= 0 Then
                ms.Write(dsPicture.Tables(0).Rows(dex)(0), 0, dsPicture.Tables(0).Rows(dex)(0).length)
                Dim imager As New Bitmap(ms)
                .PictureBox1.Width = OrigPicBoxWidth
                .PictureBox1.Height = OrigPicBoxHeight
                ms.Close()
                Dim ImageAspect As Double
                Dim BoxAspect As Double
                ImageAspect = (imager.PhysicalDimension.Height / imager.PhysicalDimension.Width)
                BoxAspect = (.PictureBox1.Height / .PictureBox1.Width)
                If ImageAspect > BoxAspect Then
                    .PictureBox1.Width = .PictureBox1.Width * BoxAspect / ImageAspect
                Else
                    .PictureBox1.Height = .PictureBox1.Height * ImageAspect / BoxAspect
                End If
                .PictureBox1.Image = imager
            Else
                .PictureBox1.Image = Nothing
            End If
            '.gCustom.Enabled = permitted("Clients", "UPDATE") And Not dsCli.Tables("Clients").Rows(.Gsel1.DataGrid.CurrentRowIndex)(4)
        End With 'oEventLog

    End Sub 'ActionOnDataGrid2_CurrentCellChanged

    Friend Sub ActionOn_Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oEventLog
            TextToCheck = .Text1.Text
            ControlBeingChecked = .Text1
            .btnSpellChkr.Enabled = True
        End With 'oEventLog

    End Sub 'ActionOnText1_GotFocus

    Friend Sub ActionOn_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oEventLog
            TextToCheck = .Edit1.Text
            ControlBeingChecked = .Edit1
            .btnSpellChkr.Enabled = True
        End With 'oEventLog

    End Sub 'ActionOnEdit1_GotFocus

End Class
