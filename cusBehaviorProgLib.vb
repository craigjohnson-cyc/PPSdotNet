Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorProgLib

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oProgLib As cntProgLib

    'Friend origHeight As Integer
    'Friend origWidth As Integer
    'Friend MouseIsDown = 0

    'Data Adapters
    Friend daProgLib As New OdbcDataAdapter

    'Data Sets
    Friend dsProgLib As New DataSet

    'Connections
    Private TabConnection As New OdbcConnection(strconn)
    Private ProgLibConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private TabCmd As OdbcCommand
    Private ProgLibCmd As OdbcCommand

    'ODBC Transactions
    Private ProgLibTrans As OdbcTransaction

    'Transaction Flags
    Friend ProgLibTransCommitted As Boolean


    Private TabCount As Integer
    Private DeferredUpdateCount As Integer
    Private nCurrentCli As Integer = -9

    Private aTabLabels(8) As String

    Private CanInsertProgLib As Boolean
    Private CanEditProgLib As Boolean
    Private CanDeleteProgLib As Boolean
    Private InLoad As Boolean = True
    Private InEdit As Boolean = False
    Private Canceling As Boolean = False

    Friend Sub ActionOnProgLib_Load(ByRef oCtrl As cntProgLib, ByRef oForm As PPSDotNet.Form1)

        oProgLib = oCtrl
        oMainForm = oForm

        ' Bind the various container controls 
        ' to procedures of this class
        '------------------------------------
        PerformLogicBindings()

        'Load Data
        '---------
        GetTabLabels()
        LoadProgramLibData()

        'Initial load, format container
        '------------------------------
        FormatContainer()

        SeeRightFields()
        p1Enabler(False)
        p2Enabler(False)
        InLoad = False

        '.ShowDialog()
        oProgLib.Visible = True
        oProgLib.btnSpellChkr.Enabled = False

    End Sub 'ActionOnProgLib_Load
    Private Sub FormatContainer()
        With oProgLib
            .Visible = False

            If FromTrainObj Then
                .GSel1.HasOptions = True
            Else
                .GSel1.HasOptions = False
            End If



            CanInsertProgLib = permitted("ProgLib", "Insert")
            CanEditProgLib = permitted("ProgLib", "Update")
            CanDeleteProgLib = permitted("ProgLib", "Delete")

            .gsel1.DataGrid.DataSource = dsProgLib
            .gsel1.DataGrid.DataMember = "ProgLib"
            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "ProgLib"

            FormatGsel("ProgLib", .GSel1)

            Dim myDataCol As New DataGridTextBoxColumn
            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Program Name"
                    .MappingName = "progdesc"
                    .Width = 0.9 * oProgLib.gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol)
                oProgLib.gsel1.DataGrid.TableStyles.Add(ts1)
            End With
            .gsel1.DataGrid.CaptionVisible = False

            .GSel1.gInsert.Visible = .GSel1.HasInsert
            .GSel1.gEdit.Visible = .GSel1.HasEdit
            .GSel1.gDelete.Visible = .GSel1.HasDelete
            .GSel1.gOptions.Visible = .GSel1.HasOptions
            .GSel1.gCustom.Visible = .GSel1.HasCustom
            .gsel1.gOK.Visible = False
            .gsel1.gCancel.Visible = False

            '      .gsel1.gInsert.Enabled = permitted("sessions", "Insert")
            '      .gsel1.gEdit.Enabled = permitted("sessions", "Update")
            '      .gsel1.gDelete.Enabled = permitted("sessions", "Delete")




            '.gsel1.gInsert.Visible = True
            '.gsel1.gEdit.Visible = True
            '.gsel1.gDelete.Visible = True
            '.gsel1.gOK.Visible = False
            '.gsel1.gCancel.Visible = False

            ' 0. progdesc, 
            .Combo1.DataBindings.Add("Text", dsProgLib, "ProgLib.domainn") ' 1. domainn, 
            .Combo2.DataBindings.Add("Text", dsProgLib, "ProgLib.criteriper") ' 7. criteriper, 
            .Text1.DataBindings.Add("Text", dsProgLib, "ProgLib.criteria") '20. criteria, 
            .Text2.DataBindings.Add("Text", dsProgLib, "ProgLib.keywords") ' 2. keywords, 
            .Text3.DataBindings.Add("Text", dsProgLib, "ProgLib.condition") ' 3. condition, 
            .Text4.DataBindings.Add("Text", dsProgLib, "ProgLib.objective") ' 4. objective, 
            .Text5.DataBindings.Add("Text", dsProgLib, "ProgLib.criterimon") ' 5. criterimon, 
            .Text6.DataBindings.Add("Text", dsProgLib, "ProgLib.criterilas") ' 6. criterilas,
            .pf2p1Edit1.DataBindings.Add("Text", dsProgLib, "ProgLib.strategy") '	8.	strategy,
            If TabCount > 1 Then
                .pf2p2Edit1.DataBindings.Add("Text", dsProgLib, "ProgLib.strategy2") '22. strategy2, 
                If TabCount > 2 Then
                    .pf2p3Edit1.DataBindings.Add("Text", dsProgLib, "ProgLib.strategy3") '23. strategy3, 
                    If TabCount > 3 Then
                        .pf2p4Edit1.DataBindings.Add("Text", dsProgLib, "ProgLib.strategy4") '24. strategy4, 
                        If TabCount > 4 Then
                            .pf2p5Edit1.DataBindings.Add("Text", dsProgLib, "ProgLib.strategy5") '25. strategy5, 
                            If TabCount > 5 Then
                                .pf2p6Edit1.DataBindings.Add("Text", dsProgLib, "ProgLib.strategy6") '26. strategy6, 
                            End If
                        End If
                    End If
                End If
            End If
            .pf1_p2_Text1.DataBindings.Add("Text", dsProgLib, "ProgLib.data") '10. data,
            .pf1_p2_Edit1.DataBindings.Add("Text", dsProgLib, "ProgLib.taskanal") '12. taskanal, 
            .pf1_p2_Edit2.DataBindings.Add("Text", dsProgLib, "ProgLib.perflevel") '16. perflevel, 
            ' 9. progmeasur, 
            '11. increase, 
            '13. taskanalcount, 
            '14. chaintype, 
            '15. indepyesno, 
            '17. perflevelcount, 
            '18. progsteps, 
            '19. progstepscount, 
            '21. totaltask, 
            '27. program_key 
        End With 'oProgLib

    End Sub
    Private Sub LoadProgramLibData()
        GetProgLibConnection()
        ProgLibTrans = ProgLibConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        ProgLibCmd.Transaction = ProgLibTrans
        ProgLibTransCommitted = False
        ' 0. progdesc, 
        ' 1. domainn, 
        ' 2. keywords, 
        ' 3. condition, 
        ' 4. objective, 
        ' 5. criterimon, 
        ' 6. criterilas, 
        ' 7. criteriper, 
        ' 8. strategy, 
        ' 9. progmeasur, 
        '10. Data, 
        '11. increase, 
        '12. taskanal, 
        '13. taskanalcount, 
        '14. chaintype, 
        '15. indepyesno, 
        '16. perflevel, 
        '17. perflevelcount, 
        '18. progsteps, 
        '19. progstepscount, 
        '20. criteria, 
        '21. totaltask, 
        '22. strategy2, 
        '23. strategy3, 
        '24. strategy4, 
        '25. strategy5, 
        '26. strategy6, 
        '27. program_key 
        Dim tq As String
        If TabCount > 1 Then
            tq = "Select progdesc, domainn, keywords, condition, objective, criterimon, criterilas, criteriper, strategy, progmeasur, data, increase, taskanal, taskanalcount, chaintype, "
            tq = tq + "indepyesno, perflevel, perflevelcount, progsteps, progstepscount, criteria, totaltask, strategy2, strategy3, strategy4, strategy5, strategy6, program_key from proglib " 'order by progdesc"
        Else
            tq = "Select progdesc, domainn, keywords, condition, objective, criterimon, criterilas, criteriper, strategy, progmeasur, data, increase, taskanal, taskanalcount, chaintype, "
            tq = tq + "indepyesno, perflevel, perflevelcount, progsteps, progstepscount, criteria, totaltask, '' as strategy2, '' as strategy3, '' as strategy4, '' as strategy5, '' as strategy6, program_key from proglib" ' order by progdesc"
        End If
        Try
            ProgLibCmd.CommandText = tq
            daProgLib.SelectCommand = ProgLibCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daProgLib)
            daProgLib.Fill(dsProgLib, "ProgLib")
            Try
                daProgLib.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                tq = "INSERT INTO PROGLIB (PROGDESC,DOMAINN, KEYWORDS, CONDITION, OBJECTIVE, CRITERIMON, CRITERILAS, CRITERIPER, STRATEGY, PROGMEASUR, DATA, INCREASE, TASKANAL, TASKANALCOUNT, CHAINTYPE, INDEPYESNO, PERFLEVEL, PERFLEVELCOUNT, PROGSTEPS, PROGSTEPSCOUNT, CRITERIA, TOTALTASK, PROGRAM_KEY) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"
                daProgLib.InsertCommand = New OdbcCommand(tq, ProgLibConnection)
                ' 0. PROGDESC, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.InsertCommand.Parameters(0).SourceColumn = "PROGDESC"
                ' 1. DOMAINN, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.InsertCommand.Parameters(1).SourceColumn = "DOMAINN"
                ' 2. KEYWORDS, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.InsertCommand.Parameters(2).SourceColumn = "KEYWORDS"
                ' 3. CONDITION, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.InsertCommand.Parameters(3).SourceColumn = "CONDITION"
                ' 4. OBJECTIVE, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.InsertCommand.Parameters(4).SourceColumn = "OBJECTIVE"
                ' 5. CRITERIMON, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Double)
                daProgLib.InsertCommand.Parameters(5).SourceColumn = "CRITERIMON"
                ' 6. CRITERILAS, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Double)
                daProgLib.InsertCommand.Parameters(6).SourceColumn = "CRITERILAS"
                ' 7. CRITERIPER, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.InsertCommand.Parameters(7).SourceColumn = "CRITERIPER"
                ' 8. STRATEGY, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Text)
                daProgLib.InsertCommand.Parameters(8).SourceColumn = "STRATEGY"
                ' 9. PROGMEASUR, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.SmallInt)
                daProgLib.InsertCommand.Parameters(9).SourceColumn = "PROGMEASUR"
                '10. DATA, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.InsertCommand.Parameters(10).SourceColumn = "DATA"
                '11. INCREASE, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Bit)
                daProgLib.InsertCommand.Parameters(11).SourceColumn = "INCREASE"
                '12. TASKANAL, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Text)
                daProgLib.InsertCommand.Parameters(12).SourceColumn = "TASKANAL"
                '13. TASKANALCOUNT, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.SmallInt)
                daProgLib.InsertCommand.Parameters(13).SourceColumn = "TASKANALCOUNT"
                '14. CHAINTYPE, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.SmallInt)
                daProgLib.InsertCommand.Parameters(14).SourceColumn = "CHAINTYPE"
                '15. INDEPYESNO, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.SmallInt)
                daProgLib.InsertCommand.Parameters(15).SourceColumn = "INDEPYESNO"
                '16. PERFLEVEL, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Text)
                daProgLib.InsertCommand.Parameters(16).SourceColumn = "PERFLEVEL"
                '17. PERFLEVELCOUNT, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.SmallInt)
                daProgLib.InsertCommand.Parameters(17).SourceColumn = "PERFLEVELCOUNT"
                '18. PROGSTEPS, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Text)
                daProgLib.InsertCommand.Parameters(18).SourceColumn = "PROGSTEPS"
                '19. PROGSTEPSCOUNT, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.SmallInt)
                daProgLib.InsertCommand.Parameters(19).SourceColumn = "PROGSTEPSCOUNT"
                '20. CRITERIA, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.InsertCommand.Parameters(20).SourceColumn = "CRITERIA"
                '21. TOTALTASK, 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Bit)
                daProgLib.InsertCommand.Parameters(21).SourceColumn = "TOTALTASK"
                '27. PROGRAM_KEY 
                daProgLib.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Int)
                daProgLib.InsertCommand.Parameters(22).SourceColumn = "PROGRAM_KEY"
                daProgLib.InsertCommand.Transaction = daProgLib.SelectCommand.Transaction
            End Try
            Try
                daProgLib.UpdateCommand = cb.GetUpdateCommand
            Catch ex2 As Exception
                tq = "UPDATE PROBLIB SET PROGDESC =?, DOMAINN =?, KEYWORDS =?, CONDITION =?, OBJECTIVE =?, CRITERIMON =?, CRITERILAS =?, CRITERIPER =?, STRATEGY =?, PROGMEASUR =?, DATA =?, INCREASE =?, TASKANAL =?, TASKANALCOUNT =?, CHAINTYPE =?, INDEPYESNO =?, PERFLEVEL =?, PERFLEVELCOUNT =?, PROGSTEPS =?, PROGSTEPSCOUNT =?, CRITERIA =?, TOTALTASK =?, WHERE PROGRAM_KEY =?"
                daProgLib.UpdateCommand = New OdbcCommand(tq, ProgLibConnection)
                ' 0. PROGDESC, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.UpdateCommand.Parameters(0).SourceColumn = "PROGDESC"
                ' 1. DOMAINN, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.UpdateCommand.Parameters(1).SourceColumn = "DOMAINN"
                ' 2. KEYWORDS, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.UpdateCommand.Parameters(2).SourceColumn = "KEYWORDS"
                ' 3. CONDITION, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.UpdateCommand.Parameters(3).SourceColumn = "CONDITION"
                ' 4. OBJECTIVE, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.UpdateCommand.Parameters(4).SourceColumn = "OBJECTIVE"
                ' 5. CRITERIMON, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Double)
                daProgLib.UpdateCommand.Parameters(5).SourceColumn = "CRITERIMON"
                ' 6. CRITERILAS, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Double)
                daProgLib.UpdateCommand.Parameters(6).SourceColumn = "CRITERILAS"
                ' 7. CRITERIPER, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.UpdateCommand.Parameters(7).SourceColumn = "CRITERIPER"
                ' 8. STRATEGY, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Text)
                daProgLib.UpdateCommand.Parameters(8).SourceColumn = "STRATEGY"
                ' 9. PROGMEASUR, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.SmallInt)
                daProgLib.UpdateCommand.Parameters(9).SourceColumn = "PROGMEASUR"
                '10. DATA, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.UpdateCommand.Parameters(10).SourceColumn = "DATA"
                '11. INCREASE, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Bit)
                daProgLib.UpdateCommand.Parameters(11).SourceColumn = "INCREASE"
                '12. TASKANAL, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Text)
                daProgLib.UpdateCommand.Parameters(12).SourceColumn = "TASKANAL"
                '13. TASKANALCOUNT, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.SmallInt)
                daProgLib.UpdateCommand.Parameters(13).SourceColumn = "TASKANALCOUNT"
                '14. CHAINTYPE, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.SmallInt)
                daProgLib.UpdateCommand.Parameters(14).SourceColumn = "CHAINTYPE"
                '15. INDEPYESNO, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.SmallInt)
                daProgLib.UpdateCommand.Parameters(15).SourceColumn = "INDEPYESNO"
                '16. PERFLEVEL, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Text)
                daProgLib.UpdateCommand.Parameters(16).SourceColumn = "PERFLEVEL"
                '17. PERFLEVELCOUNT, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.SmallInt)
                daProgLib.UpdateCommand.Parameters(17).SourceColumn = "PERFLEVELCOUNT"
                '18. PROGSTEPS, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Text)
                daProgLib.UpdateCommand.Parameters(18).SourceColumn = "PROGSTEPS"
                '19. PROGSTEPSCOUNT, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.SmallInt)
                daProgLib.UpdateCommand.Parameters(19).SourceColumn = "PROGSTEPSCOUNT"
                '20. CRITERIA, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daProgLib.UpdateCommand.Parameters(20).SourceColumn = "CRITERIA"
                '21. TOTALTASK, 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Bit)
                daProgLib.UpdateCommand.Parameters(21).SourceColumn = "TOTALTASK"
                '27. PROGRAM_KEY 
                daProgLib.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Int)
                daProgLib.UpdateCommand.Parameters(22).SourceColumn = "PROGRAM_KEY"
                daProgLib.InsertCommand.Transaction = daProgLib.InsertCommand.Transaction
            End Try
            Try
                daProgLib.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                daProgLib.DeleteCommand = New OdbcCommand("DELETE ProgLib WHERE PROGRAM_KEY = ?", ProgLibConnection)
                daProgLib.DeleteCommand.Parameters.Add("@PROGRAM_KEY", OdbcType.Int)
                daProgLib.DeleteCommand.Parameters(0).Value = "PROGRAM_KEY"
                daProgLib.DeleteCommand.Transaction = daProgLib.InsertCommand.Transaction
            End Try

        Catch ex As Exception
            MsgBox("Error: Unable to access ProgLib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ProgLib")
        End Try

    End Sub
    Private Function GetProgLibConnection() As OdbcConnection
        Try
            ProgLibConnection.Open()
            ProgLibCmd = ProgLibConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create ProgLib Connection")
        End Try
        Return ProgLibConnection
    End Function

    Private Sub p1Enabler(ByRef param As Boolean)

        With oProgLib
            If TabCount > 0 Then
                .pf2p1Edit1.Visible = True
                .pf2p1Edit1.ReadOnly = Not param
                If .pf2p1Edit1.ReadOnly Then
                    .pf2p1Edit1.BackColor = DisabledBackColor
                    .pf2p1Edit1.ForeColor = DisabledForeColor
                Else
                    .pf2p1Edit1.BackColor = ActiveBackColor
                    .pf2p1Edit1.ForeColor = ActiveForeColor
                End If
                .pf2p1Edit1.Enabled = param
                If TabCount > 1 Then
                    .pf2p2Edit1.Visible = True
                    .pf2p2Edit1.ReadOnly = Not param
                    If .pf2p2Edit1.ReadOnly Then
                        .pf2p2Edit1.BackColor = DisabledBackColor
                        .pf2p2Edit1.ForeColor = DisabledForeColor
                    Else
                        .pf2p2Edit1.BackColor = ActiveBackColor
                        .pf2p2Edit1.ForeColor = ActiveForeColor
                    End If
                    If TabCount > 2 Then
                        .pf2p3Edit1.Visible = True
                        .pf2p3Edit1.ReadOnly = Not param
                        If .pf2p3Edit1.ReadOnly Then
                            .pf2p3Edit1.BackColor = DisabledBackColor
                            .pf2p3Edit1.ForeColor = DisabledForeColor
                        Else
                            .pf2p3Edit1.BackColor = ActiveBackColor
                            .pf2p3Edit1.ForeColor = ActiveForeColor
                        End If
                        If TabCount > 3 Then
                            .pf2p4Edit1.Visible = True
                            .pf2p4Edit1.ReadOnly = Not param
                            If .pf2p4Edit1.ReadOnly Then
                                .pf2p4Edit1.BackColor = DisabledBackColor
                                .pf2p4Edit1.ForeColor = DisabledForeColor
                            Else
                                .pf2p4Edit1.BackColor = ActiveBackColor
                                .pf2p4Edit1.ForeColor = ActiveForeColor
                            End If
                            If TabCount > 4 Then
                                .pf2p5Edit1.Visible = True
                                .pf2p5Edit1.ReadOnly = Not param
                                If .pf2p5Edit1.ReadOnly Then
                                    .pf2p5Edit1.BackColor = DisabledBackColor
                                    .pf2p5Edit1.ForeColor = DisabledForeColor
                                Else
                                    .pf2p5Edit1.BackColor = ActiveBackColor
                                    .pf2p5Edit1.ForeColor = ActiveForeColor
                                End If
                                If TabCount > 5 Then
                                    .pf2p6Edit1.Visible = True
                                    .pf2p6Edit1.ReadOnly = Not param
                                    If .pf2p6Edit1.ReadOnly Then
                                        .pf2p6Edit1.BackColor = DisabledBackColor
                                        .pf2p6Edit1.ForeColor = DisabledForeColor
                                    Else
                                        .pf2p6Edit1.BackColor = ActiveBackColor
                                        .pf2p6Edit1.ForeColor = ActiveForeColor
                                    End If
                                    If TabCount > 6 Then
                                        .pf2p7Edit1.Visible = True
                                        .pf2p7Edit1.ReadOnly = Not param
                                        If .pf2p7Edit1.ReadOnly Then
                                            .pf2p7Edit1.BackColor = DisabledBackColor
                                            .pf2p7Edit1.ForeColor = DisabledForeColor
                                        Else
                                            .pf2p7Edit1.BackColor = ActiveBackColor
                                            .pf2p7Edit1.ForeColor = ActiveForeColor
                                        End If
                                        If TabCount > 7 Then
                                            .pf2p8Edit1.Visible = True
                                            .pf2p8Edit1.ReadOnly = Not param
                                            If .pf2p8Edit1.ReadOnly Then
                                                .pf2p8Edit1.BackColor = DisabledBackColor
                                                .pf2p8Edit1.ForeColor = DisabledForeColor
                                            Else
                                                .pf2p8Edit1.BackColor = ActiveBackColor
                                                .pf2p8Edit1.ForeColor = ActiveForeColor
                                            End If
                                        Else
                                            .pf2p8Edit1.Enabled = False
                                        End If
                                    Else
                                        .pf2p7Edit1.Enabled = False
                                    End If
                                Else
                                    .pf2p6Edit1.Enabled = False
                                End If
                            Else
                                .pf2p5Edit1.Enabled = False
                                .pf2p6Edit1.Enabled = False
                            End If
                        Else
                            .pf2p4Edit1.Enabled = False
                            .pf2p5Edit1.Enabled = False
                            .pf2p6Edit1.Enabled = False
                        End If
                    Else
                        .pf2p3Edit1.Enabled = False
                        .pf2p4Edit1.Enabled = False
                        .pf2p5Edit1.Enabled = False
                        .pf2p6Edit1.Enabled = False
                    End If
                Else
                    .pf2p2Edit1.Enabled = False
                    .pf2p3Edit1.Enabled = False
                    .pf2p4Edit1.Enabled = False
                    .pf2p5Edit1.Enabled = False
                    .pf2p6Edit1.Enabled = False
                End If
            Else
                .pf2p1Edit1.Enabled = False
                .pf2p2Edit1.Enabled = False
                .pf2p3Edit1.Enabled = False
                .pf2p4Edit1.Enabled = False
                .pf2p5Edit1.Enabled = False
                .pf2p6Edit1.Enabled = False
                .pf2p1Edit1.Visible = False
                .pf2p2Edit1.Visible = False
                .pf2p3Edit1.Visible = False
                .pf2p4Edit1.Visible = False
                .pf2p5Edit1.Visible = False
                .pf2p6Edit1.Visible = False
            End If
            .Text1.Enabled = param
            .Text2.Enabled = param
            .Text3.Enabled = param
            .Text4.Enabled = param
            .Text5.Enabled = param
            .Text6.Enabled = param
            .Combo1.Enabled = param
            .Combo2.Enabled = param
        End With 'oProgLib

    End Sub
    Private Sub p2Enabler(ByRef param As Boolean)

        With oProgLib
            .pf1_p2_Edit1.Enabled = True
            .pf1_p2_Edit1.ReadOnly = Not param
            If .pf1_p2_Edit1.ReadOnly Then
                .pf1_p2_Edit1.BackColor = DisabledBackColor
                .pf1_p2_Edit1.ForeColor = DisabledForeColor
            Else
                .pf1_p2_Edit1.BackColor = ActiveBackColor
                .pf1_p2_Edit1.ForeColor = ActiveForeColor
            End If
            .pf1_p2_Edit2.Enabled = param
            .pf1_p2_OptionGroup1.Enabled = param
            .pf1_p2_OptionGroup2.Enabled = param
            .pf1_p2_OptionGroup3.Enabled = param
            .pf1_p2_OptionGroup4.Enabled = param
            .pf1_p2_og1_Option1.Enabled = param
            .pf1_p2_og1_Option2.Enabled = param
            .pf1_p2_og2_Option1.Enabled = param
            .pf1_p2_og2_Option2.Enabled = param
            .pf1_p2_og3_Option1.Enabled = param
            .pf1_p2_og3_Option2.Enabled = param
            .pf1_p2_og3_Option3.Enabled = param
            .pf1_p2_og4_Option1.Enabled = param
            .pf1_p2_og4_Option2.Enabled = param
            .pf1_p2_Text1.Enabled = param
        End With 'oProgLib

    End Sub
    Private Sub SeeRightFields()

        With oProgLib
            If TabCount > 1 Then
                .TabControl2.Visible = True
                .TabControl2.Enabled = True
            Else
                .TabControl2.Visible = False
                .TabControl2.Enabled = False
            End If
            If dsProgLib.Tables("ProgLib").Rows(.gsel1.DataGrid.CurrentRowIndex)(9) = 1 Then
                .pf1_p2_Edit1.DataBindings.Clear()
                .pf1_p2_Edit1.DataBindings.Add("Text", dsProgLib, "ProgLib.taskanal") '	11.	taskanal,
            ElseIf dsProgLib.Tables("ProgLib").Rows(.gsel1.DataGrid.CurrentRowIndex)(14) = 2 _
               Or dsProgLib.Tables("ProgLib").Rows(.gsel1.DataGrid.CurrentRowIndex)(14) = 3 Then
                .pf1_p2_Edit1.DataBindings.Clear()
                .pf1_p2_Edit1.DataBindings.Add("Text", dsProgLib, "ProgLib.progsteps") '	30.	progsteps,
            Else
                .pf1_p2_Edit1.DataBindings.Clear()
                .pf1_p2_Edit1.DataBindings.Add("Text", dsProgLib, "ProgLib.taskanal") '	11.	taskanal,
            End If
            .pf1_p2_Edit1.Refresh()
            If dsProgLib.Tables("ProgLib").Rows(.gsel1.DataGrid.CurrentRowIndex)(11) = 1 Then
                '.optiongroup4.value = 1
                .pf1_p2_og4_Option1.Checked = True
                .pf1_p2_og4_Option2.Checked = False
            Else
                '.optiongroup4.value = 2
                .pf1_p2_og4_Option1.Checked = False
                .pf1_p2_og4_Option2.Checked = True
            End If
            .pf1_p2_OptionGroup3.Text = "Work on:"
            '.edit1.height = .edit2.height * 85 / 91
            If .pf1_p2_og1_Option1.Checked Then                                   '.optiongroup1.value = 1 
                .pf1_p2_OptionGroup3.Visible = False                                  '.optiongroup3.visible=false
                '.label2.visible=false
                .pf1_p2_OptionGroup2.Visible = False                                  '.optiongroup2.visible=false
                .pf1_p2_OptionGroup4.Visible = True                                   '.optiongroup4.visible=true
                '.label4.visible=true
                .pf1_p2_label7.Visible = False                                     '.label7.visible=false
                .pf1_p2_Text1.Visible = True                                       '.text1.visible=true
                .pf1_p2_label3.Visible = True                                      '.label3.visible=true
                If .pf1_p2_og4_Option2.Checked Then                               'If .optiongroup4.value = 2 Then
                    .pf1_p2_label8.Visible = True                                 '.label8.visible=true
                    .pf1_p2_label8.Text = "For each ABC Factor, "                 '.label8.caption = "For each ABC Factor, "
                    .pf1_p2_label9.Visible = True                                 '.label9.visible=true
                    .pf1_p2_label9.Text = "choose one of these answers"           '.label9.caption = "choose one of these answers"
                    .pf1_p2_label10.Visible = True                                 '.label10.visible=true
                    .pf1_p2_label10.Text = "Optional ABC Factors, one per line"    '.label10.caption = "Optional ABC Factors, one per line"
                    .pf1_p2_Edit2.Visible = True
                Else
                    .pf1_p2_label8.Visible = False                                 '.label8.visible=false
                    .pf1_p2_label9.Visible = False                                 '.label9.visible=false
                    .pf1_p2_label10.Visible = False                                 '.label10.visible=false
                    .pf1_p2_Edit1.Top = .pf1_p2_Text1.Top
                    .pf1_p2_Edit1.Visible = False
                    .pf1_p2_Edit2.Visible = False
                End If
            ElseIf .pf1_p2_og1_Option2.Checked Then '.optiongroup1.value = 2 
                .pf1_p2_Edit1.Top = .pf1_p2_Text1.Top
                .pf1_p2_OptionGroup4.Visible = False
                '.pf1_p2_label4.visible = False
                .pf1_p2_Text1.Visible = False
                .pf1_p2_label3.Visible = False
                .pf1_p2_label7.Visible = True
                .pf1_p2_Edit1.Visible = True
                .pf1_p2_label8.Visible = False
                .pf1_p2_label9.Visible = False
                .pf1_p2_Edit2.Visible = False
                .pf1_p2_label10.Visible = False
                If Not dsProgLib.Tables("ProgLib").Rows(.gsel1.DataGrid.CurrentRowIndex)(18).trim = "" Then
                    .pf1_p2_OptionGroup3.Visible = True
                    If .pf1_p2_og3_Option1.Checked Or .pf1_p2_og3_Option2.Checked Or .pf1_p2_og3_Option3.Checked Then
                        If .pf1_p2_og3_Option1.Checked Then '.optiongroup3.value = 1 Then
                            .pf1_p2_OptionGroup2.Visible = True
                        Else
                            .pf1_p2_OptionGroup2.Visible = False
                        End If
                        If (.pf1_p2_og2_Option1.Checked Or .pf1_p2_og2_Option2.Checked) _
                        And .pf1_p2_og3_Option1.Checked Then
                            .pf1_p2_Edit2.Visible = True
                            .pf1_p2_label9.Visible = True
                            .pf1_p2_label8.Visible = True
                        Else
                            .pf1_p2_Edit2.Visible = False
                            .pf1_p2_label9.Visible = False
                            .pf1_p2_label8.Visible = False
                        End If
                    Else
                        .pf1_p2_OptionGroup2.Visible = False
                    End If
                Else
                    .pf1_p2_OptionGroup2.Visible = False
                    .pf1_p2_OptionGroup3.Visible = True '&& was false
                End If
            Else
                .pf1_p2_Edit1.Top = .pf1_p2_Text1.Top
                .pf1_p2_label10.Visible = False
                .pf1_p2_label7.Visible = False
                .pf1_p2_label9.Visible = False
                .pf1_p2_OptionGroup3.Visible = False
                .pf1_p2_OptionGroup2.Visible = False
                .pf1_p2_Edit1.Visible = False
                .pf1_p2_Edit2.Visible = False
                .pf1_p2_OptionGroup4.Visible = False
                .pf1_p2_label7.Visible = False
                .pf1_p2_Text1.Visible = False
                .pf1_p2_label3.Visible = False
            End If

            If .TabControl1.SelectedTab.Name.Trim Is "TabPage1" Then '.activepage = 1 Then
                .Text3.Focus()
            ElseIf .TabControl1.SelectedTab.Name.Trim Is "TabPage2" Then '.activepage = 2 Then
                If .pf1_p2_og1_Option2.Checked Then
                    .pf1_p2_og1_Option2.Focus()
                Else
                    .pf1_p2_og1_Option1.Focus()
                End If
            End If
        End With 'oProgLib

    End Sub

    Private Sub GetTabLabels()
        Dim daTabs As New OdbcDataAdapter
        Dim dsTabs As New DataSet
        Dim recover As Boolean
        Dim tq As String
        recover = False
        GetTabConn()
        'oTabLabels.open("select tabprompt, tabseq from screenprompt where upper(screen_id) = 'ProgLib' and tabseq between 1 and 6 order by tabseq", , 1, 3)
        tq = "select tabprompt, tabseq from screenprompt where upper(screen_id) = 'ProgLib' and tabseq between 1 and 6 order by tabseq"
        Try
            TabCmd.CommandText = tq
            daTabs.SelectCommand = TabCmd
            daTabs.Fill(dsTabs, "tabs")
        Catch ex As Exception
            recover = True
            TabCount = 0
        End Try
        If dsTabs.Tables("tabs").Rows.Count > 0 Then
            ReDim aTabLabels(dsTabs.Tables("tabs").Rows.Count - 1)
            TabCount = dsTabs.Tables("tabs").Rows.Count
            'Me.SuspendLayout()
            Dim TabRow As DataRow
            Dim i As Integer = 0
            For Each TabRow In dsTabs.Tables("tabs").Rows
                'i = TabRow("tabseq")
                'If i <= 6 Then
                '    TabCount = IIf(TabCount > i, TabCount, i) 'max(tabcount,i)	'&& Count Prompt defintions
                'End If
                aTabLabels(i) = TabRow("tabprompt").trim
                i = i + 1
            Next
            'Me.ResumeLayout()
        End If
        dsTabs.Clear()
        dsTabs.Dispose()
        dsTabs = Nothing
        daTabs.Dispose()
        daTabs = Nothing

        dropconn(TabConnection)

        With oProgLib
            If TabCount > 0 Then
                'Dim LabelCount As Integer
                'LabelCount = aTabLabels.GetUpperBound(0)
                If TabCount >= 1 Then
                    .TabPage3.Text = aTabLabels(0)
                Else
                    .TabPage3.Text = "Unused"
                    .TabPage3.Visible = False
                    .TabControl2.Controls.Remove(.TabPage3)
                End If
                If TabCount >= 2 Then
                    .TabPage4.Text = aTabLabels(1)
                Else
                    .TabPage4.Text = "Unused"
                    .TabPage4.Visible = False
                    .TabControl2.Controls.Remove(.TabPage4)
                End If
                If TabCount >= 3 Then
                    .TabPage5.Text = aTabLabels(2)
                Else
                    .TabPage5.Text = "Unused"
                    .TabPage5.Visible = False
                    .TabControl2.Controls.Remove(.TabPage5)
                End If
                If TabCount >= 4 Then
                    .TabPage6.Text = aTabLabels(3)
                Else
                    .TabPage6.Text = "Unused"
                    .TabPage6.Visible = False
                    .TabControl2.Controls.Remove(.TabPage6)
                End If
                If TabCount >= 5 Then
                    .TabPage7.Text = aTabLabels(4)
                Else
                    .TabPage7.Text = "Unused"
                    .TabPage7.Visible = False
                    .TabControl2.Controls.Remove(.TabPage7)
                End If
                If TabCount >= 6 Then
                    .TabPage8.Text = aTabLabels(5)
                Else
                    .TabPage8.Text = "Unused"
                    .TabPage8.Visible = False
                    .TabControl2.Controls.Remove(.TabPage8)
                End If
                If TabCount >= 7 Then
                    .TabPage9.Text = aTabLabels(6)
                Else
                    .TabPage9.Text = "Unused"
                    .TabPage9.Visible = False
                    .TabControl2.Controls.Remove(.TabPage9)
                End If
                If TabCount >= 8 Then
                    .TabPage10.Text = aTabLabels(7)
                Else
                    .TabPage10.Text = "Unused"
                    .TabPage10.Visible = False
                    .TabControl2.Controls.Remove(.TabPage10)
                End If

            End If
        End With 'oProgLib

    End Sub
    Private Function GetTabConn() As OdbcConnection
        Try
            TabConnection.Open()
            TabCmd = TabConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return TabConnection
    End Function
    Private Sub PerformLogicBindings()

        With oProgLib
            AddHandler .pf1_p2_Edit1.TextChanged, AddressOf ActionOn_pf1_p2_Edit1_GotFocus
            AddHandler .Text5.Validating, AddressOf ActionOn_Text5_Validating
            AddHandler .Text6.Validating, AddressOf ActionOn_Text6_Validating
            AddHandler .pf1_p2_og1_Option1.CheckedChanged, AddressOf ActionOn_pf1_p2_og1_Option1_CheckedChanged
            AddHandler .pf1_p2_og1_Option2.CheckedChanged, AddressOf ActionOn_pf1_p2_og1_Option2_CheckedChanged
            AddHandler .pf1_p2_og2_Option1.CheckedChanged, AddressOf ActionOn_pf1_p2_og2_Option1_CheckedChanged
            AddHandler .pf1_p2_og2_Option2.CheckedChanged, AddressOf ActionOn_pf1_p2_og2_Option2_CheckedChanged
            AddHandler .pf1_p2_og4_Option1.CheckedChanged, AddressOf ActionOn_pf1_p2_og4_Option1_CheckedChanged
            AddHandler .pf1_p2_og4_Option2.CheckedChanged, AddressOf ActionOn_pf1_p2_og4_Option2_CheckedChanged
            AddHandler .pf1_p2_og3_Option1.CheckedChanged, AddressOf ActionOn_pf1_p2_og3_Option1_CheckedChanged
            AddHandler .pf1_p2_og3_Option2.CheckedChanged, AddressOf ActionOn_pf1_p2_og3_Option2_CheckedChanged
            AddHandler .pf1_p2_og3_Option3.CheckedChanged, AddressOf ActionOn_pf1_p2_og3_Option3_CheckedChanged
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_OK_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .Text3.GotFocus, AddressOf ActionOn_Text3_GotFocus
            AddHandler .Text4.GotFocus, AddressOf ActionOn_Text4_GotFocus
            AddHandler .Text1.GotFocus, AddressOf ActionOn_Text1_GotFocus
            AddHandler .pf2p1Edit1.GotFocus, AddressOf ActionOn_pf2p1Edit1_GotFocus
            AddHandler .pf2p2Edit1.GotFocus, AddressOf ActionOn_pf2p2Edit1_GotFocus
            AddHandler .pf2p3Edit1.GotFocus, AddressOf ActionOn_pf2p3Edit1_GotFocus
            AddHandler .pf2p4Edit1.GotFocus, AddressOf ActionOn_pf2p4Edit1_GotFocus
            AddHandler .pf2p5Edit1.GotFocus, AddressOf ActionOn_pf2p5Edit1_GotFocus
            AddHandler .pf2p6Edit1.GotFocus, AddressOf ActionOn_pf2p6Edit1_GotFocus
            AddHandler .pf1_p2_Text1.GotFocus, AddressOf ActionOn_pf1_p2_Text1_GotFocus
            AddHandler .pf1_p2_Edit1.GotFocus, AddressOf ActionOn_pf1_p2_Edit1_GotFocus
            AddHandler .pf1_p2_Edit1.LostFocus, AddressOf ActionOn_pf1_p2_Edit1_LostFocus
            AddHandler .pf1_p2_Edit2.LostFocus, AddressOf ActionOn_pf1_p2_Edit2_LostFocus
            AddHandler .pf1_p2_Edit2.GotFocus, AddressOf ActionOn_pf1_p2_Edit2_GotFocus
            AddHandler .btnApply.Click, AddressOf ActionOnApplyClick
            AddHandler .btnOK.Click, AddressOf ActionOnOkClick
            AddHandler .btnCancel.Click, AddressOf ActionOnCancelClick
            AddHandler .GSel1.gOptions.Click, AddressOf ActionOn_Gsel1_Options_Click
            AddHandler .Text2.GotFocus, AddressOf ActionOn_Text2_GotFocus
            AddHandler .Text5.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCustom.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo2.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oProgLib
    End Sub

    Friend Sub ActionOn_pf1_p2_Edit1_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            If dsProgLib.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 2 Or dsProgLib.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 3 Then '  if thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),15]=2 .or. thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),15]=3
                '.controlsource = "thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),19]"
                dsProgLib.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(18) = .pf1_p2_Edit1.Text.Trim
            Else
                '.controlsource = "thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),13]"
                dsProgLib.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(12) = .pf1_p2_Edit1.Text.Trim
            End If
        End With 'oProgLib

    End Sub 'ActionOn_pf1_p2_Edit1_TextChanged

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oProgLib.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

    Friend Sub ActionOn_Text5_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        If Not InLoad Then
            With oProgLib
                If Val(.Text5.Text.ToString.Trim) > Val(.Text6.Text.ToString.Trim) Then
                    .Text6.Text = .Text5.Text
                    .Text6.Refresh()
                End If
                If Val(.Text5.Text.ToString.Trim) <= Val(.Text6.Text.ToString.Trim) _
                Or 0 = Val(.Text6.Text.ToString.Trim) Then
                    e.Cancel = False
                Else
                    MsgBox("This value must be less than or equal to the value in the next field", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    e.Cancel = True
                End If
            End With 'oProgLib
        End If

    End Sub 'ActionOnText5_Validating

    Friend Sub ActionOn_Text6_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        If Not InLoad Then
            With oProgLib
                If Val(.Text6.Text.ToString.Trim) < Val(.Text5.Text.ToString.Trim) Then
                    MsgBox("This value must be greater than or equal to the value in the previous field.  Adjusting previous field", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                    .Text5.Text = Val(.Text6.Text.ToString.Trim)
                    .Text5.Refresh()
                    e.Cancel = False
                Else
                    e.Cancel = True
                End If
            End With 'oProgLib
        End If

    End Sub 'ActionOnText6_Validating

    Friend Sub ActionOn_pf1_p2_og1_Option1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            'If g1Insert.Text = "OK" Then
            If .pf1_p2_og1_Option1.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(9) = 1
            ElseIf .pf1_p2_og1_Option2.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(9) = 2
            End If
            If .pf1_p2_og2_Option2.Checked And .pf1_p2_og3_Option1.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(21) = True
            Else
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(21) = False
            End If
        End With 'oProgLib

        SeeRightFields()

    End Sub 'ActionOn_pf1_p2_og1_Option1_CheckedChanged

    Friend Sub ActionOn_pf1_p2_og1_Option2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        'If g1Insert.Text = "OK" Then
        With oProgLib
            If .pf1_p2_og1_Option1.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(9) = 1
            ElseIf .pf1_p2_og1_Option2.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(9) = 2
            End If
            If .pf1_p2_og2_Option2.Checked And .pf1_p2_og3_Option1.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(21) = True
            Else
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(21) = False
            End If
        End With 'oProgLib

        SeeRightFields()

    End Sub 'ActionOn_pf1_p2_og1_Option2_CheckedChanged

    Friend Sub ActionOn_pf1_p2_og2_Option1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            If .pf1_p2_og2_Option1.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(15) = 1
            ElseIf .pf1_p2_og2_Option2.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(15) = 2
            End If
        End With 'oProgLib

        SeeRightFields()

        'with thisform.pageframe1.page2
        '  if .optiongroup2.value>0
        '    .label9.visible=true
        '    .label8.visible=true
        '    .edit2.visible=true
        '  else
        '    .label9.visible=false
        '    .label8.visible=false
        '    .edit2.visible=false
        '  endif
        'endwith

    End Sub 'ActionOn_pf1_p2_og2_Option1_CheckedChanged
    Friend Sub ActionOn_pf1_p2_og2_Option2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            If .pf1_p2_og2_Option1.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(15) = 1
            ElseIf .pf1_p2_og2_Option2.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(15) = 2
            End If
        End With 'oProgLib

        SeeRightFields()

        'with thisform.pageframe1.page2
        '  if .optiongroup2.value>0
        '    .label9.visible=true
        '    .label8.visible=true
        '    .edit2.visible=true
        '  else
        '    .label9.visible=false
        '    .label8.visible=false
        '    .edit2.visible=false
        '  endif
        'endwith

    End Sub 'ActionOn_pf1_p2_og2_Option2_CheckedChanged

    Friend Sub ActionOn_pf1_p2_og4_Option1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            If .pf1_p2_og4_Option1.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(11) = 1
            ElseIf .pf1_p2_og4_Option2.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(11) = 0
            End If
        End With 'oProgLib

        SeeRightFields()

    End Sub 'ActionOn_pf1_p2_og4_Option1_CheckedChanged

    Friend Sub ActionOn_pf1_p2_og4_Option2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            If .pf1_p2_og4_Option1.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(11) = 1
            ElseIf .pf1_p2_og4_Option2.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(11) = 0
            End If
        End With 'oProgLib

        SeeRightFields()

    End Sub 'ActionOn_pf1_p2_og4_Option2_CheckedChanged

    Friend Sub ActionOn_pf1_p2_og3_Option1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            If .pf1_p2_og3_Option1.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 1
            ElseIf .pf1_p2_og3_Option2.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 2
            ElseIf .pf1_p2_og3_Option3.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 3
            End If
        End With 'oProgLib

        SeeRightFields()

    End Sub 'ActionOn_pf1_p2_og3_Option1_CheckedChanged

    Friend Sub ActionOn_pf1_p2_og3_Option2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            If .pf1_p2_og3_Option1.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 1
            ElseIf .pf1_p2_og3_Option2.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 2
            ElseIf .pf1_p2_og3_Option3.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 3
            End If
        End With 'oProgLib

        SeeRightFields()

    End Sub 'ActionOn_pf1_p2_og3_Option2_CheckedChanged

    Friend Sub ActionOn_pf1_p2_og3_Option3_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            If .pf1_p2_og3_Option1.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 1
            ElseIf .pf1_p2_og3_Option2.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 2
            ElseIf .pf1_p2_og3_Option3.Checked Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 3
            End If
        End With 'oProgLib

        SeeRightFields()

    End Sub 'ActionOn_pf1_p2_og3_Option3_CheckedChanged

    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            InEdit = False
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            Try
                .BindingContext(dsProgLib.Tables("ProgLib")).EndCurrentEdit()
                .BindingContext(dsProgLib.Tables("ProgLib")).Position = .BindingContext(dsProgLib.Tables("ProgLib")).Count - 1
                .BindingContext(dsProgLib.Tables("ProgLib")).AddNew()
                .BindingContext(dsProgLib.Tables("ProgLib")).Position = .BindingContext(dsProgLib.Tables("ProgLib")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsProgLib.Tables("ProgLib")).Position
                dsProgLib.Tables(0).Rows(NewRowDex)(0) = "" ' 0. progdesc, 
                dsProgLib.Tables(0).Rows(NewRowDex)(1) = "" ' 1. domainn, 
                dsProgLib.Tables(0).Rows(NewRowDex)(2) = "" ' 2. keywords, 
                dsProgLib.Tables(0).Rows(NewRowDex)(3) = "" ' 3. condition, 
                dsProgLib.Tables(0).Rows(NewRowDex)(4) = "" ' 4. objective, 
                dsProgLib.Tables(0).Rows(NewRowDex)(5) = "" ' 5. criterimon, 
                dsProgLib.Tables(0).Rows(NewRowDex)(6) = "" ' 6. criterilas, 
                dsProgLib.Tables(0).Rows(NewRowDex)(7) = "" ' 7. criteriper, 
                dsProgLib.Tables(0).Rows(NewRowDex)(8) = "" ' 8. strategy, 
                dsProgLib.Tables(0).Rows(NewRowDex)(9) = "" ' 9. progmeasur, 
                dsProgLib.Tables(0).Rows(NewRowDex)(10) = "" '10. Data, 
                dsProgLib.Tables(0).Rows(NewRowDex)(11) = "" '11. increase, 
                dsProgLib.Tables(0).Rows(NewRowDex)(12) = "" '12. taskanal, 
                dsProgLib.Tables(0).Rows(NewRowDex)(13) = "" '13. taskanalcount, 
                dsProgLib.Tables(0).Rows(NewRowDex)(14) = "" '14. chaintype, 
                dsProgLib.Tables(0).Rows(NewRowDex)(15) = "" '15. indepyesno, 
                dsProgLib.Tables(0).Rows(NewRowDex)(16) = "" '16. perflevel, 
                dsProgLib.Tables(0).Rows(NewRowDex)(17) = "" '17. perflevelcount, 
                dsProgLib.Tables(0).Rows(NewRowDex)(18) = "" '18. progsteps, 
                dsProgLib.Tables(0).Rows(NewRowDex)(19) = "" '19. progstepscount, 
                dsProgLib.Tables(0).Rows(NewRowDex)(20) = "" '20. criteria, 
                dsProgLib.Tables(0).Rows(NewRowDex)(21) = "" '21. totaltask, 
                dsProgLib.Tables(0).Rows(NewRowDex)(22) = "" '22. strategy2, 
                dsProgLib.Tables(0).Rows(NewRowDex)(23) = "" '23. strategy3, 
                dsProgLib.Tables(0).Rows(NewRowDex)(24) = "" '24. strategy4, 
                dsProgLib.Tables(0).Rows(NewRowDex)(25) = "" '25. strategy5, 
                dsProgLib.Tables(0).Rows(NewRowDex)(26) = "" '26. strategy6, 
                dsProgLib.Tables(0).Rows(NewRowDex)(27) = -1 '27. program_key 

                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsProgLib.Tables("ProgLib")).Count - 1
                .GSel1.DataGrid.Refresh()
                .Refresh()
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(27) = GetaKey("ProgLib")
            Catch ex As Exception
                MsgBox("Error encountered trying to add a new row to the ProgLib dataset - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            p1Enabler(True)
            p2Enabler(True)
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel1.gDelete.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oProgLib

    End Sub 'ActionOn_g1Insert_Click

    Friend Sub ActionOn_Gsel1_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            If "" <> dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(0).trim Then 'And "" <> dsProgLib.Tables("ProgLib").Rows(.gsel1.DataGrid.CurrentRowIndex)(1).trim Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                Try
                    daProgLib.Update(dsProgLib.Tables("ProgLib"))
                Catch ex As Exception
                    MsgBox("Unable to save changes - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try

                p1Enabler(True)
                p2Enabler(True)
                InEdit = True
                .GSel1.gDelete.Enabled = permitted("ProbLib", "Delete")
                .GSel1.gDelete.Visible = True
                .GSel1.gEdit.Visible = True
                .GSel1.gInsert.Visible = True
                .GSel1.gOK.Visible = False
                .GSel1.gCancel.Visible = False
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("The Program Title field must be filled out" + Chr(13) + "in order to insert this record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel1_Cancel_Click(sender, e)
                End If
            End If
        End With 'oProgLib

    End Sub 'ActionOn_g1OK_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            .BindingContext(dsProgLib.Tables("ProgLib")).CancelCurrentEdit()
            If InEdit Then
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
                dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            Else
                .BindingContext(dsProgLib.Tables("ProgLib")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            p1Enabler(True)
            p2Enabler(True)
            InEdit = False
            .GSel1.gDelete.Enabled = permitted("ProgLib", "Delete")
            .GSel1.gDelete.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
        End With 'oProgLib

    End Sub 'ActionOn_g1Cancel_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            p1Enabler(True)
            p2Enabler(True)
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            InEdit = True
            .GSel1.gDelete.Enabled = permitted("ProgLib", "Delete")
            .GSel1.gDelete.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oProgLib

    End Sub 'ActionOn_g1Edit_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            .BindingContext(dsProgLib.Tables("ProgLib")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daProgLib.Update(dsProgLib.Tables("ProgLib"))
        End With 'oProgLib

    End Sub 'ActionOn_g1Delete_Click

    Friend Sub ActionOn_Text3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProgLib
            TextToCheck = .Text3.Text
            ControlBeingChecked = .Text3
            .btnSpellChkr.Enabled = True
        End With 'oProgLib

    End Sub 'ActionOnText3_GotFocus

    Friend Sub ActionOn_Text4_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            TextToCheck = .Text4.Text
            ControlBeingChecked = .Text4
            .btnSpellChkr.Enabled = True
        End With 'oProgLib

    End Sub 'ActionOnText4_GotFocus

    Friend Sub ActionOn_Text1_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oProgLib
            TextToCheck = .Text1.Text
            ControlBeingChecked = .Text1
            .btnSpellChkr.Enabled = True
        End With 'oProgLib

    End Sub 'ActionOnText1_GotFocus

    Friend Sub ActionOn_pf2p1Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProgLib
            TextToCheck = .pf2p1Edit1.Text
            ControlBeingChecked = .pf2p1Edit1
            .btnSpellChkr.Enabled = True
        End With 'oProgLib

    End Sub 'ActionOn_pf2p1Edit1_GotFocus

    Friend Sub ActionOn_pf2p2Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProgLib
            TextToCheck = .pf2p2Edit1.Text
            ControlBeingChecked = .pf2p2Edit1
            .btnSpellChkr.Enabled = True
        End With 'oProgLib

    End Sub 'ActionOn_pf2p2Edit1_GotFocus

    Friend Sub ActionOn_pf2p3Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProgLib
            TextToCheck = .pf2p3Edit1.Text
            ControlBeingChecked = .pf2p3Edit1
            .btnSpellChkr.Enabled = True
        End With 'oProgLib

    End Sub 'ActionOn_pf2p3Edit1_GotFocus

    Friend Sub ActionOn_pf2p4Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProgLib
            TextToCheck = .pf2p4Edit1.Text
            ControlBeingChecked = .pf2p4Edit1
            .btnSpellChkr.Enabled = True
        End With 'oProgLib

    End Sub 'ActionOn_pf2p4Edit1_GotFocus

    Friend Sub ActionOn_pf2p5Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProgLib
            TextToCheck = .pf2p5Edit1.Text
            ControlBeingChecked = .pf2p5Edit1
            .btnSpellChkr.Enabled = True
        End With 'oProgLib

    End Sub 'ActionOn_pf2p1Edit5_GotFocus

    Friend Sub ActionOn_pf2p6Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProgLib
            TextToCheck = .pf2p6Edit1.Text
            ControlBeingChecked = .pf2p6Edit1
            .btnSpellChkr.Enabled = True
        End With 'oProgLib

    End Sub 'ActionOn_pf2p6Edit1_GotFocus

    Friend Sub ActionOn_pf1_p2_Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProgLib
            TextToCheck = .pf1_p2_Text1.Text
            ControlBeingChecked = .pf1_p2_Text1
            .btnSpellChkr.Enabled = True
        End With 'oProgLib

    End Sub 'ActionOn_pf1_p2_Text1_GotFocus

    Friend Sub ActionOn_pf1_p2_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProgLib
            TextToCheck = .pf1_p2_Edit1.Text
            ControlBeingChecked = .pf1_p2_Edit1
            .btnSpellChkr.Enabled = True
        End With 'oProgLib

    End Sub 'ActionOn_pf1_p2_Edit1_GotFocus

    Friend Sub ActionOn_pf1_p2_Edit1_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim sourcecol, sourcecol2 As Integer
        Dim delimStr As String = Chr(13)
        Dim cr As Char() = delimStr.ToCharArray()
        Dim workarray As String()

        SeeRightFields()

        With oProgLib
            If dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 1 _
            Or dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(9) = 1 Then
                sourcecol = 13
                sourcecol2 = 14
            Else
                sourcecol = 19
                sourcecol2 = 21
            End If
            workarray = .pf1_p2_Edit1.Text.Split(cr)
            Dim zz, zzz As Integer
            For zz = workarray.GetUpperBound(0) To 0 Step -1
                If workarray(zz) <> "" Then
                    If workarray(zz).Chars(0) = Chr(10) Then
                        workarray(zz) = workarray(zz).Remove(0, 1)
                    End If
                End If
                'If workarray(zz) = "" Then
                '    For zzz = zz To workarray.GetUpperBound(0)
                '        workarray(zzz) = workarray(zzz + 1)
                '    Next
                '    ReDim workarray(workarray.GetUpperBound(0) - 1)
                'End If
            Next
            .pf1_p2_Edit1.Text = ""
            For zz = 0 To workarray.GetUpperBound(0)
                If workarray(zz) <> "" Then
                    .pf1_p2_Edit1.Text = .pf1_p2_Edit1.Text & workarray(zz) & Chr(13) & Chr(10)
                End If
            Next
            '.dataray[max(1,.list.listindex),sourcecol2]=ct
            dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(sourcecol2) = workarray.GetUpperBound(0) + 1
        End With 'oProgLib

        'if thisform.pageframe1.page2.optiongroup1.value=1 and  thisform.pageframe1.page2.optiongroup4.value=2 and  ""<>trim(this.value)  and  ""<>trim(this.parent.edit2.value)
        ' ''If Me.pf1_p2_og1_Option1.Checked And Me.pf1_p2_og4_Option2.Checked _
        ' ''And "" <> pf1_p2_Edit1.Text.Trim And "" <> pf1_p2_Edit2.Text.Trim Then
        ' ''    'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),34]=true
        ' ''    dsProgLib.Tables("ProgLib").Rows(Me.gsel1.DataGrid.CurrentRowIndex)(33) = True
        ' ''Else
        ' ''    'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),34]=false
        ' ''    dsProgLib.Tables("ProgLib").Rows(Me.gsel1.DataGrid.CurrentRowIndex)(33) = False
        ' ''End If

    End Sub 'ActionOn_pf1_p2_Edit1_LostFocus

    Friend Sub ActionOn_pf1_p2_Edit2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProgLib
            TextToCheck = .pf1_p2_Edit2.Text
            ControlBeingChecked = .pf1_p2_Edit2
            .btnSpellChkr.Enabled = True
        End With 'oProgLib

    End Sub 'ActionOn_pf1_p2_Edit2_GotFocus

    Friend Sub ActionOn_pf1_p2_Edit2_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        'count perf. levels, get rid of blank lines, store count to perflevelcount field.
        Dim delimStr As String = Chr(13)
        Dim cr As Char() = delimStr.ToCharArray()
        Dim workarray As String()

        With oProgLib
            workarray = .pf1_p2_Edit2.Text.Split(cr)
            Dim zz, zzz As Integer
            For zz = workarray.GetUpperBound(0) To 0 Step -1
                If workarray(zz) <> "" Then
                    If workarray(zz).Chars(0) = Chr(10) Then
                        workarray(zz) = workarray(zz).Remove(0, 1)
                    End If
                End If
                If workarray(zz) = "" Then
                    For zzz = zz To workarray.GetUpperBound(0)
                        workarray(zzz) = workarray(zzz + 1)
                    Next
                    ReDim workarray(workarray.GetUpperBound(0) - 1)
                End If
            Next
            .pf1_p2_Edit2.Text = ""
            For zzz = zz To workarray.GetUpperBound(0)
                .pf1_p2_Edit2.Text = .pf1_p2_Edit2.Text & workarray(zz) & Chr(13) & Chr(10)
            Next
            dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(17) = workarray.GetUpperBound(0) + 1
        End With 'oProgLib

        ' ''If Me.pf1_p2_og1_Option1.Checked And Me.pf1_p2_og4_Option2.Checked _
        ' ''And "" <> pf1_p2_Edit2.Text.Trim And "" <> pf1_p2_Edit1.Text.Trim Then
        ' ''    'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),34]=true
        ' ''    dsProgLib.Tables("ProgLib").Rows(Me.gsel1.DataGrid.CurrentRowIndex)(33) = True
        ' ''Else
        ' ''    'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),34]=false
        ' ''    dsProgLib.Tables("ProgLib").Rows(Me.gsel1.DataGrid.CurrentRowIndex)(33) = False
        ' ''End If

    End Sub 'ActionOn_pf1_p2_Edit2_LostFocus

    Friend Sub ActionOnApplyClick(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            oProgLib.BindingContext(dsProgLib.Tables("ProgLib")).EndCurrentEdit()
            daProgLib.Update(dsProgLib.Tables("ProgLib"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            ProgLibTrans.Commit()
            ProgLibTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save ProgLib changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsProgLib.Tables("ProgLib").Rows(oProgLib.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()

        dropconn(ProgLibConnection)
        dsProgLib.Clear()
        LoadProgramLibData()
        'If glcustom_calif Then
        '   do rebuild_tsi
        'endif

    End Sub 'ActionOnApplyClick

    Friend Sub ActionOnOkClick(ByVal sender As System.Object, ByVal e As System.EventArgs)
        If FromTrainObj Then
            With oProgLib
                SelectedProg.ProgLibProgTitle = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(0)   ' 0. progdesc, 
                SelectedProg.ProgLibCondition = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(3)   ' 3. condition, 
                SelectedProg.ProgLibObjective = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(4)   ' 4. objective, 
                SelectedProg.ProgLibCriteriMon = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(5)   ' 5. criterimon, 
                SelectedProg.ProgLibCriteriLas = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(6)   ' 6. criterilas, 
                SelectedProg.ProgLibCriteriPer = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(7)   ' 7. criteriper, 
                SelectedProg.ProgLibStrategy = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(8)   ' 8. strategy, 
                SelectedProg.ProgLibProgMeasur = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(9)   ' 9. progmeasur, 
                SelectedProg.ProgLibData = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(10)  '10. Data, 
                SelectedProg.ProgLibIncrease = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(11)  '11. increase, 
                SelectedProg.ProgLibTaskAnal = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(12)  '12. taskanal, 
                SelectedProg.ProgLibTaskAnalCount = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(13)  '13. taskanalcount, 
                SelectedProg.ProgLibChainType = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(14)  '14. chaintype, 
                SelectedProg.ProgLibIndepYesNo = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(15)  '15. indepyesno, 
                SelectedProg.ProgLibPerfLevel = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(16)  '16. perflevel, 
                SelectedProg.ProgLibPerfLevelCount = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(17) '17. perflevelcount, 
                SelectedProg.ProgLibProgSteps = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(18)  '18. progsteps, 
                SelectedProg.ProgLibProgStepsCount = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(19)  '19. progstepscount, 
                SelectedProg.ProgLibTotalTask = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(21)  '21. totaltask,
                SelectedProg.ProgLibCriteria = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(20)  '20. criteria,
                SelectedProg.ProgLibStrategy2 = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(22)  '22. strategy2, 
                SelectedProg.ProgLibStrategy3 = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(23)  '23. strategy3, 
                SelectedProg.ProgLibStrategy4 = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(24) '24. strategy4, 
                SelectedProg.ProgLibStrategy5 = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(25)  '25. strategy5, 
                SelectedProg.ProgLibStrategy6 = dsProgLib.Tables("ProgLib").Rows(.GSel1.DataGrid.CurrentRowIndex)(26)  '26. strategy6, 
            End With 'oProgLib

            '    If FromNCompLib Then
            '        ncompform.gettrainobjlist()
            '        ncompform.pageframe1.page2.combo6.Requery()
            '        If ncompform.pageframe1.page2.gsel1.bok.visible Then
            'ncompform.pageframe1.page2.combo6.listindex=ascan(ncompform.trainobjray,thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex,1)],1,0,1,8)
            '            ncompform.pageframe1.page2.combo6.refresh()
            '        End If
            '    End If
        Else
            'No Action Taken
        End If

        Try
            oProgLib.BindingContext(dsProgLib.Tables("ProgLib")).EndCurrentEdit()
            daProgLib.Update(dsProgLib.Tables("ProgLib"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            ProgLibTrans.Commit()
            ProgLibTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save ProgLib changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try

        dsProgLib.Clear()
        dsProgLib.Dispose()
        dsProgLib = Nothing
        daProgLib.Dispose()
        daProgLib = Nothing

    End Sub 'ActionOnOkClick

    Friend Sub ActionOnCancelClick(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Canceling = True
        ProgLibTrans.Rollback()
        dsProgLib.Clear()
        dsProgLib.Dispose()
        dsProgLib = Nothing
        daProgLib.Dispose()
        daProgLib = Nothing

    End Sub 'ActionOnCancelClick

    Friend Sub ActionOn_Gsel1_Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        ActionOnOkClick(sender, e)

    End Sub 'ActionOn_g1Options_Click

    Friend Sub ActionOn_Text2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oProgLib
            .btnSpellChkr.Enabled = True
            TextToCheck = .Text2.Text
            ControlBeingChecked = .Text2
        End With 'oProgLib

    End Sub 'ActionOnText2_GotFocus

End Class
