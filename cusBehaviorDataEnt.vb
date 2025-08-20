Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorDataEnt

    Friend HoldOpenCliKey As Integer
    Friend HoldOpenLast As String
    Friend HoldOpenFirst As String
    Friend HoldOpenMiddle As String
    Friend HoldOpenObjKey As Integer
    Friend HoldOpenObjNam As String
    Friend HoldOpenObjNo As String
    Friend CloseConnection As Boolean
    Friend LastDayMon As String
    Friend CriteriMon As Integer
    Friend CriteriPer As Integer
    Friend CriteriLas As Integer
    Friend Increase As Integer
    Friend Attain As Integer
    Friend GraphBegins As Date
    Friend GraphEnds As Date
    Friend MonGraphBegins As Date
    Friend MonGraphEnds As Date
    Friend DefBegins As Date
    Friend MinimumTopVal As Integer
    Friend QuestionAsked As String

    Friend origHeight As Integer
    Friend origWidth As Integer
    Friend MouseIsDown = 0
    Friend da_SysInfo As New OdbcDataAdapter
    Friend ds_SysInfo As New DataSet
    Friend inedit As Boolean
    Private SysInfoConnection As New OdbcConnection(strconn)
    Private SysInfo_Cmd As OdbcCommand

    Friend Structure struControls
        Friend left As Integer
        Friend height As Integer
        Friend width As Integer
        Friend caption As String
        Friend visible As Boolean
        Friend enabled As Boolean
    End Structure
    Friend ogs() As struControls
    Friend PerfLevels() As Integer
    Friend TaskAnal() As String
    Friend TTgrid() As Integer

    'Variables for DataGrid g1 - sessions
    Friend g1_ButtonCount As Integer
    Friend has_g1_Insert As Boolean = True
    Friend has_g1_Edit As Boolean = True
    Friend has_g1_Delete As Boolean = True
    Friend has_g1_Options As Boolean = True
    Friend has_g1_Custom As Boolean = True
    Friend da_sessions As New OdbcDataAdapter
    Friend ds_sessions As New DataSet
    Private sessions_Connectiion As New OdbcConnection(strconn)
    Private sessions_Cmd As OdbcCommand
    Dim sessions_Trans As OdbcTransaction
    Friend sessions_TransCommitted As Boolean

    'Variables for DataGrid g2 - prognote
    Friend g2_ButtonCount As Integer
    Friend has_g2_Insert As Boolean = True
    Friend has_g2_Edit As Boolean = True
    Friend has_g2_Delete As Boolean = True
    Friend has_g2_Options As Boolean = True
    Friend has_g2_Custom As Boolean = True
    Friend da_prognote As New OdbcDataAdapter
    Friend ds_prognote As New DataSet
    Private prognote_Connection As New OdbcConnection(strconn)
    Private prognote_Cmd As OdbcCommand
    Dim prognote_Trans As OdbcTransaction
    Friend prognote_TransCommitted As Boolean

    Friend Sub ActionOnDataEnt_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim ratio As Integer = 0

        DataEntForm = PPSmain.DataEnt
        HoldOpenCliKey = openclikey
        HoldOpenLast = openlast
        HoldOpenFirst = openfirst
        HoldOpenMiddle = openmiddle
        HoldOpenObjKey = OpenObjKey
        HoldOpenObjNam = OpenObjNam
        HoldOpenObjNo = OpenObjNo
        CloseConnection = False
        OpenObjKey = OpenObjKey
        Try
            SysInfoConnection.Open()
            SysInfo_Cmd = SysInfoConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Try
            SysInfo_Cmd.CommandText = "SELECT LASTDAYMON FROM SYSINFO"
            da_SysInfo.SelectCommand = SysInfo_Cmd
            da_SysInfo.Fill(ds_SysInfo, "sysinfo")
        Catch ex As Exception
            MsgBox("Error executing:  " + SysInfo_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try

        LastDayMon = ds_SysInfo.Tables(0).Rows(0)(0)
        ds_SysInfo.Clear()

        Dim da_Objectiv As New OdbcDataAdapter
        Dim ds_Objectiv As New DataSet
        Dim Objectiv_Cmd As OdbcCommand
        Objectiv_Cmd = SysInfoConnection.CreateCommand
        Dim ooq As String

        ' 0. startdate                                              
        ' 1. target                                                 
        ' 2. subtarstep                                            
        ' 3. topsess                                               
        ' 4. criterimon                                            
        ' 5. criteriper 
        ' 6. criterilas                                            
        ' 7. increase 
        ' 8. usesubtarg 
        ' 9. progstepscount
        '10. chaintype

        ooq = "select startdate, target, subtarstep, (select top 1 sessions.endedat from sessions where sessions.obj_key=objectiv.obj_key order by sessions.endedat desc) as topsess, criterimon, criteriper, criterilas, CASE when PROGMEASUR=2 then CAST(1 as bit) "
        ooq = ooq + "else increase END as increase, usesubtarg, progstepscount, chaintype from objectiv where obj_key=" + OpenObjKey.ToString.Trim
        Try
            Objectiv_Cmd.CommandText = ooq
            da_Objectiv.SelectCommand = Objectiv_Cmd
            da_Objectiv.Fill(ds_Objectiv, "Objectiv")
        Catch ex As Exception
            MsgBox("Error executing:  " + Objectiv_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        CriteriMon = ds_Objectiv.Tables(0).Rows(0)(4) '.fields("criterimon").value
        CriteriPer = ds_Objectiv.Tables(0).Rows(0)(5) '.fields("criteriper").value
        CriteriLas = ds_Objectiv.Tables(0).Rows(0)(6) '.fields("criterilas").value
        Increase = ds_Objectiv.Tables(0).Rows(0)(7) '.fields("increase").value
        If ds_Objectiv.Tables(0).Rows(0)(8) Then 'oObjectiv.fields("usesubtarg").value Then
            Attain = ds_Objectiv.Tables(0).Rows(0)(2) '.fields("subtarstep").value
        Else
            If ds_Objectiv.Tables(0).Rows(0)(9) > 0 And Increase Then '.fields("progstepscount").value > 0 And Me.Increase Then
                Me.Attain = ds_Objectiv.Tables(0).Rows(0)(9) '.fields("progstepscount").value
            Else
                If ds_Objectiv.Tables(0).Rows(0)(10) = 1 Then '.fields("chaintype").value = 1 Then
                    Me.Attain = 100
                Else
                    Me.Attain = 0
                End If
            End If
        End If
        'ds_Objectiv.Clear()
        Dim da_TempRecSet As New OdbcDataAdapter
        Dim ds_TempRecSet As New DataSet
        Dim TempRecSet_Cmd As OdbcCommand
        TempRecSet_Cmd = SysInfoConnection.CreateCommand
        Try
            TempRecSet_Cmd.CommandText = "select mon_ending, mon_begins from prognote where obj_key= " + OpenObjKey.ToString.Trim + " order by mon_ending desc"
            da_TempRecSet.SelectCommand = TempRecSet_Cmd
            da_TempRecSet.Fill(ds_TempRecSet, "TempRecSet")
        Catch ex As Exception
            MsgBox("Error executing:  " + TempRecSet_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End Try
        With Me
            If ds_TempRecSet.Tables(0).Rows.Count > 0 Then
                GraphBegins = DateAdd(DateInterval.Day, 1, ds_TempRecSet.Tables(0).Rows(0)(0)) 'ttod(oTempRecSet.fields("mon_ending").value) + 1
                GraphEnds = #1/1/1900#
                MonGraphEnds = GraphEnds
                MonGraphBegins = ds_TempRecSet.Tables(0).Rows(ds_TempRecSet.Tables(0).Rows.Count - 1)(1) 'oTempRecSet.fields("mon_begins").value
            Else
                'graphbegins=max(ttod(oObjectiv.fields("startdate").value),date()-day(date())+1-day(date()-day(date())) )
                Dim wkDate1 As Date = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now) 'day(date()-day(date())) )
                wkDate1 = DateAdd(DateInterval.Day, 1, wkDate1) '+1
                Dim wkDate As Date = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, wkDate1), DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))
                'Dim wkDate As Date = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, DateAdd(DateInterval.Day, 1 - DatePart(DateInterval.Day, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))), DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now)))

                'graphbegins=max(ttod(oObjectiv.fields("startdate").value),date()-day(date()) +1-day(date()-day(date())) )
                GraphBegins = IIf(wkDate > ds_Objectiv.Tables(0).Rows(0)(0), wkDate, ds_Objectiv.Tables(0).Rows(0)(0))
                Dim da_Ses1 As New OdbcDataAdapter
                Dim ds_Ses1 As New DataSet
                Dim Ses1_Cmd As OdbcCommand
                Ses1_Cmd = SysInfoConnection.CreateCommand
                Try
                    Ses1_Cmd.CommandText = "select min(ddate) as minend from sessions where obj_key= " + OpenObjKey.ToString.Trim
                    da_Ses1.SelectCommand = Ses1_Cmd
                    da_Ses1.Fill(ds_Ses1, "Ses1")
                Catch ex As Exception
                    MsgBox("Error executing:  " + Ses1_Cmd.CommandText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                'If (Not oSes1.eof) And Not isnull(oSes1.fields("minend").value) Then
                If ds_Ses1.Tables(0).Rows.Count > 0 AndAlso Not ds_Ses1.Tables(0).Rows(0)(0).Equals(System.DBNull.Value) Then
                    'begin2 = ttod(oSes1.fields("minend").value) + 1 - Day(ttod(oSes1.fields("minend").value))
                    Dim begin2 As Date = DateAdd(DateInterval.Day, 1 + (DatePart(DateInterval.Day, ds_Ses1.Tables(0).Rows(0)(0)) * -1), ds_Ses1.Tables(0).Rows(0)(0))
                    If begin2 < GraphBegins Then
                        GraphBegins = begin2
                    End If
                    ds_Ses1.Clear()
                End If
                GraphEnds = #1/1/1900#
                MonGraphBegins = ds_Objectiv.Tables(0).Rows(0)(0) 'ttod(oObjectiv.fields("startdate").value)
                MonGraphEnds = Now()
            End If
            '.defbegins=max(ttod(oObjectiv.fields("startdate").value),date()-day(date())+1-day(date()-day(date())) )
            Dim wkDate1a As Date = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now) 'day(date()-day(date())) )
            wkDate1a = DateAdd(DateInterval.Day, 1, wkDate1a) '+1
            Dim wkDate2 As Date = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, wkDate1a), DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))
            DefBegins = IIf(wkDate2 > ds_Objectiv.Tables(0).Rows(0)(0), wkDate2, ds_Objectiv.Tables(0).Rows(0)(0))
            MinimumTopVal = Math.Max(ds_Objectiv.Tables(0).Rows(0)(2), ds_Objectiv.Tables(0).Rows(0)(3)) 'oObjectiv.fields("subtarstep").value, oObjectiv.fields("topsess").value)
        End With
        ds_TempRecSet.Clear()
        ds_Objectiv.Clear()
        Try
            SysInfoConnection.Close()
        Catch ex As Exception
        End Try

        With DataEntForm
            'parameters(isreadonly)
            If IsReadOnly Then
                has_g1_Insert = False
                .g1_Insert.Enabled = False
                has_g1_Edit = False
                .g1_Edit.Enabled = False
                has_g1_Delete = False
                .g1_Delete.Enabled = False
                has_g1_Insert = False
                .g2_Insert.Enabled = False
                has_g2_Edit = False
                .g2_Edit.enabled = False
                has_g2_Delete = False
                .g2_Delete.enabled = False
            End If
            'local(oTempRecSet, steps_key, scale1_key, scale2_key, z, lab, ogs, holdsource)
            'thisform.holdhelp = helpvect
            'helpvect = "DATAENT"
            Dim formcap As String = "Data Entry and Progress Notes for "
            QuestionAsked = "adsglkjagyasdf"
            'With thisform
            .Text = formcap + openfirst.Trim + (" " + openmiddle).Trim + " " + openlast.Trim + " Obj. " + OpenObjNo + " - " + OpenObjNam
            'holdcc = .closeconnection
            '.closeconnection = False
            'DoDefault()
            '.closeconnection = holdcc
            LoadObj()

            Load_sessions_Data()
            .DataGrid1.DataSource = ds_sessions
            .DataGrid1.DataMember = "sessions"

            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "sessions"
            Dim myDataCol1 As New DataGridTextBoxColumn

            ' Copy from green list those fields which will be displayed in the datagrid
            ' 

            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Obj #"
                    .MappingName = "objno"
                    .Width = 0.07 * DataEntForm.DataGrid1.Width '50 '.DataGrid1.Width
                    .NullText = String.Empty
                End With

                'Repeat the following block for each column to be displayed in the datagrid

                'ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                'With .Item(1)                              'Remember to change the Item number!!
                '    .HeaderText = "Objective Title"
                '    .MappingName = "title"
                '    .Width = 0.4 * .DataGrid1.Width  '50 '.DataGrid1.Width
                '    .NullText = String.Empty
                'End With

                ts1.GridColumnStyles.Add(myDataCol1)
                DataEntForm.DataGrid1.TableStyles.Add(ts1)
            End With
            .DataGrid1.CaptionVisible = False


            g1_ButtonCount = 0
            If has_g1_Insert Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            If has_g1_Edit Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            If has_g1_Delete Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            If has_g1_Options Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            If has_g1_Custom Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            .g1_Insert.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Edit.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Delete.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Options.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Custom.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_OK.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Cancel.Top = .DataGrid1.Top + .DataGrid1.Height
            ratio = (100 / g1_ButtonCount) * 0.01
            If has_g1_Insert Then
                .g1_Insert.Width = .DataGrid1.Width * ratio
                .g1_Insert.Left = .DataGrid1.Left
                If has_g1_Edit Then
                    .g1_Edit.Width = .DataGrid1.Width * ratio
                    .g1_Edit.Left = .g1_Insert.Left + .g1_Insert.Width
                    If has_g1_Delete Then
                        .g1_Delete.Width = .DataGrid1.Width * ratio
                        .g1_Delete.Left = .g1_Edit.Left + .g1_Edit.Width
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Delete.Left + .g1_Delete.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Delete.Left + .g1_Delete.Width
                            End If
                        End If
                    Else
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Edit.Left + .g1_Edit.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Edit.Left + .g1_Edit.Width
                            End If
                        End If
                    End If
                Else
                    If has_g1_Delete Then
                        .g1_Delete.Width = .DataGrid1.Width * ratio
                        .g1_Delete.Left = .g1_Insert.Left + .g1_Insert.Width
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Delete.Left + .g1_Delete.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Delete.Left + .g1_Delete.Width
                            End If
                        End If
                    Else
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Insert.Left + .g1_Insert.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Insert.Left + .g1_Insert.Width
                            End If
                        End If
                    End If
                End If
            Else
                If has_g1_Edit Then
                    .g1_Edit.Width = .DataGrid1.Width * ratio
                    .g1_Edit.Left = .DataGrid1.Left
                    If has_g1_Delete Then
                        .g1_Delete.Width = .DataGrid1.Width * ratio
                        .g1_Delete.Left = .g1_Edit.Left + .g1_Edit.Width
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Delete.Left + .g1_Delete.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Delete.Left + .g1_Delete.Width
                            End If
                        End If
                    Else
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Edit.Left + .g1_Edit.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Edit.Left + .g1_Edit.Width
                            End If
                        End If
                    End If
                Else
                    If has_g1_Delete Then
                        .g1_Delete.Width = .DataGrid1.Width * ratio
                        .g1_Delete.Left = .DataGrid1.Left
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Delete.Left + .g1_Delete.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Delete.Left + .g1_Delete.Width
                            End If
                        End If
                    Else
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .DataGrid1.Left
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .DataGrid1.Left
                            End If
                        End If
                    End If
                End If
            End If
            .g1_OK.Width = .DataGrid1.Width * 0.5
            .g1_Cancel.Width = .g1_OK.Width
            .g1_OK.Left = .DataGrid1.Left
            .g1_Cancel.Left = .g1_OK.Left + .g1_OK.Width
            .g1_Insert.Visible = has_g1_Insert
            .g1_Edit.Visible = has_g1_Edit
            .g1_Delete.Visible = has_g1_Delete
            .g1_Options.Visible = has_g1_Options
            .g1_Custom.Visible = has_g1_Custom
            .g1_OK.Visible = False
            .g1_Cancel.Visible = False
            .g1_Insert.Enabled = permitted("sessions", "Insert")
            .g1_Edit.Enabled = permitted("sessions", "Update")
            .g1_Delete.Enabled = permitted("sessions", "Delete")
            sessions_Enabler(False)
            'Add Databindings here


        End With 'DataEntForm


        '    prevper = .pageframe1.page2.gsel1.rowcount
        'declare .periods[prevper+1,2]
        '.periods[1,1]="<current period>"
        '.periods[1,2]=0
        '    For z = 1 To prevper
        '  .periods[z+1,1]=.pageframe1.page2.gsel1.dataray[z,1]
        '  .periods[z+1,2]=.pageframe1.page2.gsel1.dataray[z,24]
        '    Next
        '    With .pageframe1.page1.combo2
        '        holdsource = .rowsource
        '        .rowsource = ""
        '        .rowsource = holdsource
        '        .listindex = 1
        '        .pageframe1.page1.OleControl1.PerfLevbkcolor = .pageframe1.page1.backcolor
        '        'Public form_dataent
        '        'form_dataent = this
        '        .pageframe1.page1.gsel1.binsert.setfocus()
        '        .windowstate = 2
        '        If ppsnewway And False Then
        '            With .pageframe1.page1
        '                .command1.visible = True
        '                .command2.visible = True
        '                .command3.visible = True
        '                .Label8.visible = True
        '                endwith()
        'endif
        '        end with()
        '    thisform.progress_note_edited = True
        '    thisform.container2left = thisform.pageframe1.page2.container2.left
        '    thisform.container2top = thisform.pageframe1.page2.container2.top
        '    thisform.pageframe1.page2.container2.left = thisform.pageframe1.page2.container2.left + 6000
        '    thisform.pageframe1.page2.container2.top = thisform.pageframe1.page2.container2.top + 6000

    End Sub 'ActionOnDataEnt_Load
    Private Sub sessions_Enabler(ByVal param As Boolean)

    End Sub
    Public Sub LoadObj()
        '        'local(oTempRecSet, steps_key, scale1_key, scale2_key, z, lab, ogs, og)
        '        z = 1
        '        Do While True
        '            If Type("this.pageframe1.page1.container2.Label" + LTrim(Str(z, 4))) = "O" Then
        '                og = evaluate("this.pageframe1.page1.container2.Label" + LTrim(Str(z, 4)))
        '                og.visible = False
        '                og = ""
        '                release(og)
        '            Else
        '                Exit Do
        '            End If
        '            z = z + 1
        '        Loop
        '        z = 1
        '        Do While True
        '            If Type("this.pageframe1.page1.container2.OptionSet" + LTrim(Str(z, 4))) = "O" Then
        '                og = evaluate("this.pageframe1.page1.container2.OptionSet" + LTrim(Str(z, 4)))
        '                og.visible = False
        '                og = ""
        '                release(og)
        '            Else
        '                Exit Do
        '            End If
        '            z = z + 1
        '        Loop

        '        Try
        '            SysInfoConnection.Open()
        '            temprecsetCmd = SysInfoConnection.CreateCommand
        '        Catch ex As Exception
        '            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        '        End Try
        '        trq = "select objno, usebaselin, basestep, usesubtarg, subtarstep, env_factor, totaltask, progsteps, taskanal, perflevel, startdate, target, chaintype, progstepscount, CASE when PROGMEASUR=2 then CAST(1 as bit) else increase end as increase,"
        '        trq = trq + "(select top 1 sessions.endedat from sessions where sessions.obj_key=objectiv.obj_key order by sessions.endedat desc) as topsess, progmeasur, resp_key, evalmon, evalday from objectiv where obj_key = " + LTrim(Str(OpenObjKey, 15))
        '        oTempRecSet = CreateObject("adodb.recordset")
        '        oTempRecSet.ActiveConnection = oConnection
        '        oTempRecSet.Open(trq, , 1, 3)
        '        thisform.start = dtoc(ttod(oTempRecSet.fields("startdate").value))
        '        thisform.evalmon = oTempRecSet.fields("evalmon").value
        '        thisform.evalday = oTempRecSet.fields("evalday").value
        '        thisform.decrease = Not oTempRecSet.fields("increase").value
        '        With this
        '            If oTempRecSet.fields("chaintype").value = 1 Or oTempRecSet.fields("progmeasur").value = 1 Then
        '                this.graphbasezero = True
        '            Else
        '                this.graphbasezero = False
        '            End If
        '            .usebaselin = oTempRecSet.fields("usebaselin").value
        '            .basestep = oTempRecSet.fields("basestep").value
        '            .usesubtarg = oTempRecSet.fields("usesubtarg").value
        '            .subtarstep = oTempRecSet.fields("subtarstep").value
        '            If .subtarstep = 0 And oTempRecSet.fields("progstepscount").value > 0 Then
        '                .subtarstep = oTempRecSet.fields("progstepscount").value
        '            End If
        '            If .usebaselin And Not oTempRecSet.fields("increase").value Then
        '                .subtarstep = .basestep
        '            End If
        '            .totaltask = oTempRecSet.fields("chaintype").value = 1  '&&oTempRecSet.fields("totaltask").value
        '            .env_factor = oTempRecSet.fields("env_factor").value
        '            .startdate = ttod(oTempRecSet.fields("startdate").value)
        '            .target = ttod(oTempRecSet.fields("target").value)
        '            .chaintype = oTempRecSet.fields("chaintype").value
        '            .progmeasur = oTempRecSet.fields("progmeasur").value
        '            .resp_key = oTempRecSet.fields("resp_key").value
        '            .minimumtopval = max(.subtarstep, 1)
        '            If Not isnull(oTempRecSet.fields("topsess").value) Then
        '                If .minimumtopval < oTempRecSet.fields("topsess").value Then
        '                    .minimumtopval = oTempRecSet.fields("topsess").value
        '                End If
        '            End If
        '            If Not isnull(oTempRecSet.fields("progstepscount").value) Then
        '                If oTempRecSet.fields("progstepscount").value > 0 Then
        '                    If .minimumtopval < oTempRecSet.fields("progstepscount").value Then
        '                        .minimumtopval = oTempRecSet.fields("progstepscount").value
        '                    End If
        '                End If
        '            End If
        '        End With
        '        mprogsteps = oTempRecSet.fields("progsteps").value
        '        mtaskanal = oTempRecSet.fields("taskanal").value
        '        mperflevels = oTempRecSet.fields("perflevel").value
        '        Do While Right(mprogsteps, 2) = Chr(13) + Chr(10)
        '            mprogsteps = Trim(subs(mprogsteps, 1, Len(mprogsteps) - 2))
        '        Loop
        '        Do While Right(mtaskanal, 2) = Chr(13) + Chr(10)
        '            mtaskanal = Trim(subs(mtaskanal, 1, Len(mtaskanal) - 2))
        '        Loop
        '        Do While Right(mperflevels, 2) = Chr(13) + Chr(10)
        '            mperflevels = Trim(subs(mperflevels, 1, Len(mperflevels) - 2))
        '        Loop
        '        this.perflevelscount = memlines(mperflevels)
        '        this.taskanalcount = memlines(mtaskanal)
        '        oTempRecSet.Close()
        '        Dim ogs(0)
        '        'ogs[1]=""
        '        With this.pageframe1.page1
        '            If totaltask Or env_factor Then
        '                progstepscount = 0
        '                perflevelscount = memlines(mperflevels)
        '                ReDim PerfLevels(Math.Max(0, perflevelscount))
        '                _MLINE = 0
        '                For z = 1 To perflevelscount
        '                    perflevels([z] = mline(mperflevels, 1, _MLINE))
        '                Next
        '                taskanalcount = memlines(mtaskanal)
        '                ReDim TaskAnal(Math.Max(0, taskanalcount))
        '                ReDim TTgrid(Math.Max(0, taskanalcount))
        '                taskanal(0) = ""
        '                ttgrid(0) = 0
        '                _MLINE = 0
        '    rec1ttval=thisform.pageframe1.page1.gsel1.dataray[1,8]
        '                For z = 1 To this.taskanalcount
        '                    this.taskanal([z] = mline(mtaskanal, 1, _MLINE))
        '                    If z <= Len(rec1ttval) Then
        '                        numslice = Val(subs(rec1ttval, z, 1))
        '                        If numslice > 0 And numslice <= min(8, this.perflevelscount) Then
        '                            this.ttgrid([z] = numslice)
        '                        Else
        '                            this.ttgrid([z] = 0)
        '                        End If
        '                    Else
        '                        this.ttgrid([z] = 0)
        '                    End If
        '                Next
        '                leftedge = .container2.width * 0.25
        '                topedge = .OLEControl1.height + 8
        '                matrixwide = (.container2.width * 0.69) - 3
        '                matrixhigh = .container2.height - (.OLEControl1.height + 8)
        '    declare thisform.ttgrid[max(1,this.taskanalcount)]
        '    declare ogs[min(16,max(1,this.taskanalcount))]

        '                If this.perflevelscount > 0 And this.taskanalcount > 0 Then
        '                    .OLEControl1.perflevcount = this.perflevelscount
        '                    If this.perflevelscount > 0 Then
        '        .OLEControl1.Perflev1=this.perflevels[1]
        '                        If this.perflevelscount > 1 Then
        '          .OLEControl1.Perflev2=this.perflevels[2]
        '                            If this.perflevelscount > 2 Then
        '            .OLEControl1.Perflev3=this.perflevels[3]
        '                                If this.perflevelscount > 3 Then
        '              .OLEControl1.Perflev4=this.perflevels[4]
        '                                    If this.perflevelscount > 4 Then
        '                .OLEControl1.Perflev5=this.perflevels[5]
        '                                        If this.perflevelscount > 5 Then
        '                  .OLEControl1.Perflev6=this.perflevels[6]
        '                                            If this.perflevelscount > 6 Then
        '                    .OLEControl1.Perflev7=this.perflevels[7]
        '                                                If this.perflevelscount > 7 Then
        '                      .OLEControl1.Perflev8=this.perflevels[8]
        '                                                Else
        '                                                    .OLEControl1.Perflev8 = ""
        '                                                End If
        '                                            Else
        '                                                .OLEControl1.Perflev7 = ""
        '                                            End If
        '                                        Else
        '                                            .OLEControl1.Perflev6 = ""
        '                                        End If
        '                                    Else
        '                                        .OLEControl1.Perflev5 = ""
        '                                    End If
        '                                Else
        '                                    .OLEControl1.Perflev4 = ""
        '                                End If
        '                            Else
        '                                .OLEControl1.Perflev3 = ""
        '                            End If
        '                        Else
        '                            .OLEControl1.Perflev2 = ""
        '                        End If
        '                    Else
        '                        .OLEControl1.Perflev1 = ""
        '                    End If
        '                    For y = 1 To this.perflevelscount
        '        tempprop=evaluate( 'this.pageframe1.page1.OLEControl1.Perflev'+ltrim(str(y,4)) )
        '        tempprop=this.perflevels[y]
        '                        tempprop = ""
        '                        release(tempprop)
        '                    Next
        '                    For z = 1 To min(16, this.taskanalcount)
        '        if type('this.pageframe1.page1.container2.OptionSet'+ltrim(str(z,4)))="U"
        '          .container2.AddObject('OptionSet'+ltrim(str(z,4)),'matrixrow')
        '                        End If
        '        ogs[z]=evaluate( 'this.pageframe1.page1.container2.OptionSet'+ltrim(str(z,4)) )
        '                        ogs([z].borderstyle = 0)
        '                        ogs([z].buttoncount = min(this.perflevelscount, 8))
        '                        ogs([z].controlsource = "thisform.ttgrid[thisform.ttgridbase+" + LTrim(Str(z, 4)) + "]")
        '                        ogs([z].top = ((z - 1) / min(16, this.taskanalcount)) * matrixhigh + topedge)
        '                        ogs([z].left = leftedge)
        '                        ogs([z].height = (matrixhigh / min(16, this.taskanalcount)) - 2)
        '                        ogs([z].width = matrixwide - 4)
        '                        tleft = 5
        '        bwid=((ogs[z].width-10)/this.perflevelscount)-4
        '                        For y = 1 To min(this.perflevelscount, 8)
        '          ogs[z].buttons[y].style=1
        '          ogs[z].buttons[y].forecolor=rgb(128,128,128)
        '          ogs[z].buttons[y].caption=subs(this.perflevels[y],1,1)
        '          ogs[z].buttons[y].picture="sqrad.bmp"
        '          ogs[z].buttons[y].downpicture="sqradblk.bmp"
        '          ogs[z].buttons[y].width=bwid
        '          ogs[z].buttons[y].height=ogs[z].height-2
        '          ogs[z].buttons[y].left=tleft
        '          ogs[z].buttons[y].top=1
        '                            tleft = tleft + bwid + 4
        '                        Next
        '        ogs[z].value=this.ttgrid[z]
        '        if type('this.pageframe1.page1.container2.Label'+ltrim(str(z,4)))="U"
        '          .container2.AddObject('Label'+ltrim(str(z,4)),'steplabel')
        '                        End If
        '        lab=evaluate( 'this.pageframe1.page1.container2.Label'+ltrim(str(z,4)) )
        '        lab.caption=trim(ltrim(this.taskanal[z]))
        '                        lab.left = 4
        '                        lab.top = ((z - 1) / min(16, this.taskanalcount)) * matrixhigh + topedge + 4
        '                        lab.width = leftedge - 8
        '        lab.height=max(10,ogs[z].height-12)
        '                        lab.fontsize = max(7, min(Int(lab.height * 0.65), lab.fontsize))
        '                        lab.enabled = True
        '                        lab.visible = True
        '                        lab.wordwrap = True
        '                        lab = ""
        '                        ogs([z].visible = True)
        '                    Next
        '                End If
        '                For z = 1 To min(16, this.taskanalcount)
        '                    ogs([z] = "")
        '                Next
        '                .OLEControl1.visible = True
        '                .OLEControl2.visible = True
        '                .OLEControl2.value = 0
        '                .OLEControl2.max = max(0, this.taskanalcount - 16)
        '                release(ogs)
        '            Else
        '                leftedge = 8
        '                topedge = 8
        '                matrixwide = .container2.width - 16
        '                matrixhigh = .container2.height - 16
        '                this.progstepscount = memlines(mprogsteps)
        '    declare this.progsteps[max(1,this.progstepscount)]
        '                If CompatMode Then
        '      declare ogs[max(1,this.progstepscount+this.perflevelscount+this.taskanalcount)]
        '                    alllabelcount = this.progstepscount + this.perflevelscount + this.taskanalcount
        '                Else
        '      declare ogs[max(1,this.progstepscount)]
        '                    this.perflevelscount = 0
        '                    this.taskanalcount = 0
        '                    alllabelcount = this.progstepscount
        '                End If
        '    this.progsteps[1]=""
        '                _MLINE = 0
        '                If this.chaintype = 3 Then
        '                    zfrom = this.progstepscount
        '                    zto = 1
        '                    zstep = -1
        '                Else
        '                    zfrom = 1
        '                    zto = this.progstepscount
        '                    zstep = 1
        '                End If
        '                For z = zfrom To zto Step zstep
        '      do case
        '      case z<=this.progstepscount
        '                        this.progsteps([z] = mline(mprogsteps, 1, _MLINE))
        '        mcap=this.progsteps[z]
        '      case z<=this.progstepscount+this.perflevelscount
        '        this.perflevels[z-this.progstepscount]=mline(mperflevels,1,_MLINE)
        '        mcap=this.perflevels[z]
        '                        otherwise()
        '        this.taskanal[z-(this.progstepscount+this.perflevelscount)]=mline(mtaskanal,1,_MLINE)
        '        mcap=this.taskanal[z]
        '                        endcase()
        '      if type('.container2.Label'+ltrim(str(z,4)))="U"
        '        .container2.AddObject('Label'+ltrim(str(z,4)),'steplabel')
        '                        End If
        '      ogs[z]=evaluate( 'this.pageframe1.page1.container2.Label'+ltrim(str(z,4)) )
        '                        ogs([z].top = ((z - 1) / alllabelcount) * matrixhigh + topedge)
        '                        ogs([z].left = leftedge)
        '                        ogs([z].height = (matrixhigh / alllabelcount) - 2)
        '                        ogs([z].width = matrixwide - 4)
        '                        ogs([z].caption = LTrim(Str(z)) + ") " + mcap)
        '                        ogs([z].visible = True)
        '                        ogs([z].enabled = False)
        '    next
        '                If CompatMode And thisform.perflevelscount > 0 Then
        '                    _MLINE = 0
        '                    zfrom = this.progstepscount + 1
        '                    zto = this.progstepscount + this.perflevelscount
        '                    zstep = 1
        '                    For z = zfrom To zto Step zstep
        '                        scal1tex = mline(mperflevels, 1, _MLINE)
        '        if type('.container2.Label'+ltrim(str(z,4)))="U"
        '          .container2.AddObject('Label'+ltrim(str(z,4)),'scale1label')
        '                        End If
        '        ogs[z]=evaluate( 'this.pageframe1.page1.container2.Label'+ltrim(str(z,4)) )
        '                        ogs([z].top = ((z - 1) / alllabelcount) * matrixhigh + topedge)
        '                        ogs([z].left = leftedge)
        '                        ogs([z].height = (matrixhigh / alllabelcount) - 2)
        '                        ogs([z].width = matrixwide - 4)
        '                        ogs([z].caption = LTrim(Str(z + 1 - zfrom)) + ") " + scal1tex)
        '                        ogs([z].visible = True)
        '                        ogs([z].forecolor = RGB(0, 0, 128))
        '                        ogs([z].enabled = False)
        '                    Next
        '                End If
        '                If CompatMode And thisform.perflevelscount > 0 And thisform.taskanalcount > 0 Then
        '                    _MLINE = 0
        '                    zfrom = this.progstepscount + this.perflevelscount + 1
        '                    zto = this.progstepscount + this.perflevelscount + thisform.taskanalcount
        '                    zstep = 1
        '                    For z = zfrom To zto Step zstep
        '                        scal2tex = mline(mtaskanal, 1, _MLINE)
        '        if type('.container2.Label'+ltrim(str(z,4)))="U"
        '          .container2.AddObject('Label'+ltrim(str(z,4)),'scale2label')
        '                        End If
        '        ogs[z]=evaluate( 'this.pageframe1.page1.container2.Label'+ltrim(str(z,4)) )
        '                        ogs([z].top = ((z - 1) / alllabelcount) * matrixhigh + topedge)
        '                        ogs([z].left = leftedge)
        '                        ogs([z].height = (matrixhigh / alllabelcount) - 2)
        '                        ogs([z].width = matrixwide - 4)
        '                        ogs([z].caption = LTrim(Str(z + 1 - zfrom)) + ") " + scal2tex)
        '                        ogs([z].visible = True)
        '                        ogs([z].enabled = False)
        '                    Next
        '                End If
        '                .OLEControl1.visible = False
        '                .OLEControl2.visible = False
        '                For z = 1 To this.progstepscount
        '                    ogs([z] = "")
        '                Next
        '            End If
        '            endwith()
        '            If this.progstepscount > this.minimumtopval Then
        '                this.minimumtopval = this.progstepscount
        '            End If
        '            oTempRecSet = ""
        '            oSchedule = CreateObject("ADODB.Recordset")
        '            oSchedule.ActiveConnection = oConnection
        '            skedopen = "select sum(cast(rmonday as int)) as mondays, sum(cast(rtuesday as int)) as tuesdays, sum(cast(rwednesday as int)) as wednesdays, sum(cast(rthursday as int)) as thursdays, sum(cast(rfriday as int)) as fridays, sum(cast(rsaturday as int)) "
        '            skedopen = skedopen + " as saturdays, sum(cast(rsunday as int)) as sundays from schedule where obj_key=" + LTrim(Str(OpenObjKey, 14))
        '            oSchedule.Open(skedopen, , 1, 3)
        '            With thisform
        '  declare .daytimes[7]
        '  .daytimes[1]=oSchedule.fields("sundays").value
        '  .daytimes[2]=oSchedule.fields("mondays").value
        '  .daytimes[3]=oSchedule.fields("tuesdays").value
        '  .daytimes[4]=oSchedule.fields("wednesdays").value
        '  .daytimes[5]=oSchedule.fields("thursdays").value
        '  .daytimes[6]=oSchedule.fields("fridays").value
        '  .daytimes[7]=oSchedule.fields("saturdays").value
        '  if isnull(thisform.daytimes[1])
        '                    For z = 1 To 7
        '                        .daytimes([z] = 0)
        '                    Next
        '                End If
        '  .totaltimes=.daytimes[1]+.daytimes[2]+.daytimes[3]+.daytimes[4]+.daytimes[5]+.daytimes[6]+.daytimes[7]
        '  For Each Error In oConnection.Errors
        '    if error.number<>0
        '      elog=elog+Error.Description+" (Error #"+ltrim(str(Error.Number,14))+")"+chr(13)+chr(10)
        '                    End If
        '  Next Error
        '                If "" <> elog Then
        '                    timedmessage(elog)
        '                End If
        '                oSchedule.Close()
        '                oSchedule = ""
        '                oObjectiv2 = CreateObject("ADODB.Recordset")
        '                oObjectiv2.ActiveConnection = oConnection
        '                oObjectiv2.Open("select objno,progtitle,priority,obj_key from objectiv where objectiv.is_current=1 and objectiv.client_key =" + LTrim(Str(openclikey)))
        '                alobdex = 0
        '  declare .objchoices[2,2]
        '                Do While Not oObjectiv2.eof
        '                    If oObjectiv2.fields("priority").value Then
        '                        alobdex = alobdex + 1
        '      declare .objchoices[alobdex+2,2]
        '      .objchoices[alobdex,1]=ltrim(trim(oObjectiv2.fields("objno").value))+" "+trim(oObjectiv2.fields("progtitle").value)+iif(oObjectiv2.fields("priority").value,""," (Hold)")
        '      .objchoices[alobdex,2]=oObjectiv2.fields("obj_key").value
        '                    End If
        '                    oObjectiv2.MoveNext()
        '                    enddo()
        '  .objchoices[alobdex+1,1]="Select another person"
        '  .objchoices[alobdex+2,1]="Find another objective with same responsible person"
        '                    oObjectiv2.Close()
        '                    oObjectiv2 = ""
        '                    release(oObjectiv2)
        '                    och = ascan(.objchoices, OpenObjKey)
        '                    If och > 0 Then
        '                        .pageframe1.page1.combo1.listindex = asubscript(.objchoices, och, 1)
        '                        .pageframe1.page2.combo2.listindex = asubscript(.objchoices, och, 1)
        '                    End If
        '                    .pageframe1.page1.combo1.requery()
        '                    .pageframe1.page1.combo1.refresh()
        '                    .pageframe1.page2.combo2.requery()
        '                    .pageframe1.page2.combo2.refresh()
        '                    .pageframe1.page1.ppsgraph1.minimumtopval = .minimumtopval
        '                    .pageframe1.page2.ppsgraph1.minimumtopval = .minimumtopval
        '  if .graphends={}
        '    if ctod(.pageframe1.page1.gsel1.dataray[1,1])>=max(.graphbegins+1,min(gomonth(.graphbegins-1,2),date()) )
        '      .graphends=ctod(.pageframe1.page1.gsel1.dataray[1,1])
        '                        Else
        '      .graphends=max(.graphbegins+1,min(gomonth(.graphbegins-1,2),date()) )
        '                        End If
        '                    End If
        '                    .loadsessiondata()
        '                    endwith()
        '                    With thisform.pageframe1.page1.combo1
        '                        .rowsourcetype = 5
        '                        .rowsource = "thisform.objchoices"
        '                        .columncount = 1
        '                        endwith()
        '                        With thisform.pageframe1.page2.combo2
        '                            .rowsourcetype = 5
        '                            .rowsource = "thisform.objchoices"
        '                            .columncount = 1
        '                            endwith()
        '                            With thisform
        '                                .loadprognotedata()
        '                                If .perflevelscount > 0 And .taskanalcount > 0 And .chaintype = 1 Then
        '                                    .pageframe1.page3.PPSGraph1.loadtotaltask()
        '                                    .pageframe1.page3.enabled = True
        '                                Else
        '                                    .pageframe1.page3.enabled = False
        '                                End If
        '                                .checksigs()
        '                                endwith()
        '                                If mcloseconnection Then
        '  do dropconn
        '*!*		  oConnection.Close
        '*!*		  oConnection=""
        '*!*		  release oConnection
        'endif
        '                                With thisform.pageframe1.page2
        '  if .gsel1.dataray[.gsel1.list.listindex,19]="Yes"
        '                                        .Label5.caption = "Signed By"
        '                                        .gsel1.bedit.Caption = "Revise"
        '                                        .gsel1.bdelete.Enabled = UserIsSysAdmin
        '                                    Else
        '                                        .Label5.caption = "Written By"
        '                                        .gsel1.bedit.Caption = "Edit"
        '                                        .gsel1.bdelete.Enabled = True
        '                                    End If
        '                                    endwith()
        '                                    thisform.pageframe1.page1.gsel1.textbox2.isnumeric = thisform.progmeasur = 1

    End Sub
    Public Sub Load_sessions_Data()
        '        local(tq)
        'do getconn
        '            oObjectiv = CreateObject("adodb.recordset")
        '            oObjectiv.ActiveConnection = oConnection
        '            oObjectiv.Open("select taskanal, perflevel, chaintype, env_factor from objectiv where obj_key=" + LTrim(Str(OpenObjKey)), , 1, 3)
        '            mtaskanal = Trim(oObjectiv.fields("taskanal").value)
        '            mperflevels = Trim(oObjectiv.fields("perflevel").value)
        '            thisform.totaltask = oObjectiv.fields("chaintype").value = 1  '&&oTempRecSet.fields("totaltask").value
        '            thisform.env_factor = oObjectiv.fields("env_factor").value
        '            Do While Right(mtaskanal, 2) = Chr(13) + Chr(10)
        '                mtaskanal = Trim(subs(mtaskanal, 1, Len(mtaskanal) - 2))
        '                enddo()
        '                Do While Right(mperflevels, 2) = Chr(13) + Chr(10)
        '                    mperflevels = Trim(subs(mperflevels, 1, Len(mperflevels) - 2))
        '                    enddo()
        '                    this.perflevelscount = memlines(mperflevels)
        '                    this.taskanalcount = memlines(mtaskanal)
        '                    oObjectiv.Close()
        'oObjectiv=''
        '                    release(oObjectiv)
        'do dropconn
        'do case
        'case compatmode  and  thisform.totaltask=False  and  thisform.env_factor=False  and  thisform.perflevelscount>0   and  thisform.taskanalcount>0
        '  do case
        '  case thisform.graphends={}  and  thisform.graphbegins={}
        '                                tq = "select ddate,str(endedat,4) as endedat,str(scale1step,4) as scale1step,str(scale2step,4) as scale2step,str(multisess,3) as multisess,isnull(rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle,'') as staffull,staff.staff_key as resp_key,"
        '                                tq = tq + "ttvalues,scale1step as s1s,scale2step as s2s,objectiv.startdate,ses_key from sessions left outer join objectiv on objectiv.obj_key=sessions.obj_key left outer join staff on sessions.resp_key=staff.staff_key where sessions.obj_key=" + LTrim(Str(OpenObjKey, 12)) + " order "
        '                                tq = tq + "by ddate desc"
        '  case thisform.graphends={}
        '                                tq = "select ddate,str(endedat,4) as endedat,str(scale1step,4) as scale1step,str(scale2step,4) as scale2step,str(multisess,3) as multisess,isnull(rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle,'') as staffull,staff.staff_key as resp_key,"
        '                                tq = tq + "ttvalues,scale1step as s1s,scale2step as s2s,objectiv.startdate,ses_key from sessions left outer join objectiv on objectiv.obj_key=sessions.obj_key left outer join staff on sessions.resp_key=staff.staff_key where ddate>="
        '                                tq = tq + "cast('" + dtoc(thisform.graphbegins) + "' as datetime) and sessions.obj_key=" + LTrim(Str(OpenObjKey, 12)) + " order by ddate desc"
        '  case thisform.graphbegins={}
        '                                tq = "select ddate,str(endedat,4) as endedat,str(scale1step,4) as scale1step,str(scale2step,4) as scale2step,str(multisess,3) as multisess,isnull(rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle,'') as staffull,staff.staff_key as resp_key,"
        '                                tq = tq + "ttvalues,scale1step as s1s,scale2step as s2s,objectiv.startdate,ses_key from sessions left outer join objectiv on objectiv.obj_key=sessions.obj_key left outer join staff on sessions.resp_key=staff.staff_key where ddate<="
        '                                tq = tq + "cast('" + dtoc(thisform.graphends) + "' as datetime) and sessions.obj_key=" + LTrim(Str(OpenObjKey, 12)) + " order by ddate desc"
        '                                otherwise()
        '                                tq = "select ddate,str(endedat,4) as endedat,str(scale1step,4) as scale1step,str(scale2step,4) as scale2step,str(multisess,3) as multisess,isnull(rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle,'') as staffull,staff.staff_key as resp_key,"
        '                                tq = tq + "ttvalues,scale1step as s1s,scale2step as s2s,objectiv.startdate,ses_key from sessions left outer join objectiv on objectiv.obj_key=sessions.obj_key left outer join staff on sessions.resp_key=staff.staff_key where ddate>="
        '                                tq = tq + "cast('" + dtoc(thisform.graphbegins) + "' as datetime) and ddate<=cast('" + dtoc(thisform.graphends) + "' as datetime) and sessions.obj_key=" + LTrim(Str(OpenObjKey, 12)) + " order by ddate desc"
        '                                endcase()
        '                                thisform.pageframe1.page1.Label4.caption = "Sc1"
        '                                thisform.pageframe1.page1.Label5.caption = "Sc2"
        '                                thisform.pageframe1.page1.Label6.caption = "#Ses"
        'case compatmode  and  thisform.totaltask=False  and  thisform.env_factor=False  and  thisform.perflevelscount>0
        '  do case
        '  case thisform.graphends={}  and  thisform.graphbegins={}
        '                                    tq = "select ddate,str(endedat,4) as endedat,str(scale1step,4) as scale1step,str(sessions.minutes,4) as minutes,str(multisess,3) as multisess,isnull(rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle,'') as staffull,staff.staff_key as resp_key,"
        '                                    tq = tq + "ttvalues,scale1step as s1s,scale2step as s2s,objectiv.startdate,ses_key from sessions left outer join objectiv on objectiv.obj_key=sessions.obj_key left outer join staff on sessions.resp_key=staff.staff_key where sessions.obj_key=" + LTrim(Str(OpenObjKey, 12)) + " order "
        '                                    tq = tq + "by ddate desc"
        '  case thisform.graphends={}
        '                                    tq = "select ddate,str(endedat,4) as endedat,str(scale1step,4) as scale1step,str(sessions.minutes,4) as minutes,str(multisess,3) as multisess,isnull(rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle,'') as staffull,staff.staff_key as resp_key,"
        '                                    tq = tq + "ttvalues,scale1step as s1s,scale2step as s2s,objectiv.startdate,ses_key from sessions left outer join objectiv on objectiv.obj_key=sessions.obj_key left outer join staff on sessions.resp_key=staff.staff_key where ddate>="
        '                                    tq = tq + "cast('" + dtoc(thisform.graphbegins) + "' as datetime) and sessions.obj_key=" + LTrim(Str(OpenObjKey, 12)) + " order by ddate desc"
        '  case thisform.graphbegins={}
        '                                    tq = "select ddate,str(endedat,4) as endedat,str(scale1step,4) as scale1step,str(sessions.minutes,4) as minutes,str(multisess,3) as multisess,isnull(rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle,'') as staffull,staff.staff_key as resp_key,"
        '                                    tq = tq + "ttvalues,scale1step as s1s,scale2step as s2s,objectiv.startdate,ses_key from sessions left outer join objectiv on objectiv.obj_key=sessions.obj_key left outer join staff on sessions.resp_key=staff.staff_key where ddate<="
        '                                    tq = tq + "cast('" + dtoc(thisform.graphends) + "' as datetime) and sessions.obj_key=" + LTrim(Str(OpenObjKey, 12)) + " order by ddate desc"
        '                                    otherwise()
        '                                    tq = "select ddate,str(endedat,4) as endedat,str(scale1step,4) as scale1step,str(sessions.minutes,4) as minutes,str(multisess,3) as multisess,isnull(rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle,'') as staffull,staff.staff_key as resp_key,"
        '                                    tq = tq + "ttvalues,scale1step as s1s,scale2step as s2s,objectiv.startdate,ses_key from sessions left outer join objectiv on objectiv.obj_key=sessions.obj_key left outer join staff on sessions.resp_key=staff.staff_key where ddate>="
        '                                    tq = tq + "cast('" + dtoc(thisform.graphbegins) + "' as datetime) and ddate<=cast('" + dtoc(thisform.graphends) + "' as datetime) and sessions.obj_key=" + LTrim(Str(OpenObjKey, 12)) + " order by ddate desc"
        '                                    endcase()
        '                                    thisform.pageframe1.page1.Label4.caption = "Scl"
        '                                    thisform.pageframe1.page1.Label5.caption = "Min"
        '                                    thisform.pageframe1.page1.Label6.caption = "#Ses"
        '                                    otherwise()
        '  do case
        '  case thisform.graphends={}  and  thisform.graphbegins={}
        '                                        tq = "select ddate,str(endedat,4) as endedat,str(sessions.minutes,4) as minutes,str(multisess,3) as multisess,str(classize,3) as classize,isnull(rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle,'') as staffull,staff.staff_key as resp_key,"
        '                                        tq = tq + "ttvalues,scale1step,scale2step,objectiv.startdate,ses_key from sessions left outer join objectiv on objectiv.obj_key=sessions.obj_key left outer join staff on sessions.resp_key=staff.staff_key where sessions.obj_key=" + LTrim(Str(OpenObjKey, 12)) + " order "
        '                                        tq = tq + "by ddate desc"
        '  case thisform.graphends={}
        '                                        tq = "select ddate,str(endedat,4) as endedat,str(sessions.minutes,4) as minutes,str(multisess,3) as multisess,str(classize,3) as classize,isnull(rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle,'') as staffull,staff.staff_key as resp_key,"
        '                                        tq = tq + "ttvalues,scale1step,scale2step,objectiv.startdate,ses_key from sessions left outer join objectiv on objectiv.obj_key=sessions.obj_key left outer join staff on sessions.resp_key=staff.staff_key where ddate>="
        '                                        tq = tq + "cast('" + dtoc(thisform.graphbegins) + "' as datetime) and sessions.obj_key=" + LTrim(Str(OpenObjKey, 12)) + " order by ddate desc"
        '  case thisform.graphbegins={}
        '                                        tq = "select ddate,str(endedat,4) as endedat,str(sessions.minutes,4) as minutes,str(multisess,3) as multisess,str(classize,3) as classize,isnull(rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle,'') as staffull,staff.staff_key as resp_key,"
        '                                        tq = tq + "ttvalues,scale1step,scale2step,objectiv.startdate,ses_key from sessions left outer join objectiv on objectiv.obj_key=sessions.obj_key left outer join staff on sessions.resp_key=staff.staff_key where ddate<="
        '                                        tq = tq + "cast('" + dtoc(thisform.graphends) + "' as datetime) and sessions.obj_key=" + LTrim(Str(OpenObjKey, 12)) + " order by ddate desc"
        '                                        otherwise()
        '                                        tq = "select ddate,str(endedat,4) as endedat,str(sessions.minutes,4) as minutes,str(multisess,3) as multisess,str(classize,3) as classize,isnull(rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle,'') as staffull,staff.staff_key as resp_key,"
        '                                        tq = tq + "ttvalues,scale1step,scale2step,objectiv.startdate,ses_key from sessions left outer join objectiv on objectiv.obj_key=sessions.obj_key left outer join staff on sessions.resp_key=staff.staff_key where ddate>="
        '                                        tq = tq + "cast('" + dtoc(thisform.graphbegins) + "' as datetime) and ddate<=cast('" + dtoc(thisform.graphends) + "' as datetime) and sessions.obj_key=" + LTrim(Str(OpenObjKey, 12)) + " order by ddate desc"
        '                                        endcase()
        '                                        thisform.pageframe1.page1.Label4.caption = "Min."
        '                                        thisform.pageframe1.page1.Label5.caption = "#Ses"
        '                                        thisform.pageframe1.page1.Label6.caption = "ClSz"
        '                                        endcase()
        '                                        thisform.pageframe1.page1.gsel1.query = tq
        '                                        thisform.pageframe1.page1.gsel1.list.ListIndex = 1
        '                                        thisform.pageframe1.page2.gsel1.list.ListIndex = 1
        '*thisform.refresh

    End Sub

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        DataEntForm.MyBase.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

    Friend Sub ActionOnTextBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With DataEntForm
            .MyBase.btnSpellChkr.Enabled = True
            TextToCheck = .TextBox1.Text
            ControlBeingChecked = .TextBox1
        End With 'DataEntForm

    End Sub 'ActionOnTextBox1_GotFocus


End Class
