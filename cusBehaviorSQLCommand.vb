Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Imports System.Reflection
Imports SysInfo = System.Windows.Forms.SystemInformation

Public Class cusBehaviorSQLCommand

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oSqlCommand As cntSqlCommand

    'Data Adapters
    Friend daSQLcmd As New OdbcDataAdapter

    'Data Sets
    Friend dsSQLcmd As New DataSet

    'Connections
    Private oConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private oCmd As OdbcCommand

    'ODBC Transactions
    Private oTrans As OdbcTransaction

    'Transaction Flags
    Private oTransCommitted As Boolean = False



    Private IsEditable As Boolean = True
    Private FirstTime As Boolean = True
    Private TableNam As String = ""
    Private TableNum As Integer = 0
    Private HaveDisplayedData As Boolean = False

    Friend Sub ActionOnSQLCommand_Load(ByRef oCtrl As cntSqlCommand, ByRef oForm As PPSDotNet.Form1)

        oSqlCommand = oCtrl
        oMainForm = oForm

        If FirstTime Then
            FirstTime = False

            PerformLogicBindings()

            FormatContainer()
        Else
            StartTransaction()
        End If


    End Sub 'ActionOnSQLCommand_Load

    Private Sub FormatContainer()
        With oSqlCommand
            .Visible = False

            .btnSpellChkr.Enabled = False
            If Directory.Exists("i:\dev\odbcpps") And Not (SysInfo.UserName = "kara" Xor SysInfo.UserName = "janet") Then
                .Command2.Visible = True
            End If
            .btnApply.Visible = False
            .btnSpellChkr.Visible = False
            .btnOK.Text = "Execute"
            Try
                If oTransCommitted Then
                    StartTransaction()
                End If
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create TimeSlips Connection")
            End Try
            .Edit1.Focus()
        End With 'oSqlCommand

    End Sub

    Private Sub StartTransaction()
        oConnection.Open()
        oCmd = oConnection.CreateCommand
        oTrans = oConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        oCmd.Transaction = oTrans
        oTransCommitted = False
    End Sub

    Private Sub PerformLogicBindings()
        With oSqlCommand
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .Edit1.GotFocus, AddressOf ActionOn_Edit1_GotFocus
            AddHandler .Command3.Click, AddressOf ActionOn_Command3_Click
            AddHandler .Command2.Click, AddressOf ActionOn_Command2_Click

        End With 'oSqlCommand
    End Sub

    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Dim adPersistXML As Integer = 1
        Dim changecount As Integer = 0
        IsEditable = True
        'if "ADVANSECUR"$upper(trim(thisform.edit1.value)) and right(trim(thisform.edit1.value),1)="0" and "UPDATE"$upper(trim(thisform.edit1.value))
        '  on selection bar 13 of agency do securitysleeve
        '  advansecur=.f.
        '  thisform.memume=.t.
        '        End If
        '*if "UPDATE SYSINFO SET ADVANSECUR=1"==upper(trim(thisform.edit1.value))
        'if "ADVANSECUR"$upper(trim(thisform.edit1.value)) and right(trim(thisform.edit1.value),1)="1" and "UPDATE"$upper(trim(thisform.edit1.value))
        '  on selection bar 13 of agency do form secur2
        '  advansecur=.t.
        '  thisform.memume=.t.
        '        End If

        With oSqlCommand
            If .Edit1.Text.ToUpper.Trim.IndexOf("SOREVHIST") >= 0 And .Edit1.Text.ToUpper.Trim.IndexOf("UPDATE") >= 0 Then 'if "SOREVHIST"$upper(trim(thisform.edit1.value)) and "UPDATE"$upper(trim(thisform.edit1.value))
                If .Edit1.Text.Trim.Substring(.Edit1.Text.LastIndexOf("=") + 1, .Edit1.Text.Length - .Edit1.Text.LastIndexOf("=")) = userstafky.ToString.Trim Then 'If subs(Trim(thisform.edit1.value), rat("=", thisform.edit1.value) + 1, Len(thisform.edit1.value) - rat("=", thisform.edit1.value)) = LTrim(Str(userstafky)) Then
                    If .Edit1.Text.Substring(.Edit1.Text.IndexOf("=") + 1, 1) = "0" Then 'If subs(Trim(thisform.edit1.value), at("=", thisform.edit1.value) + 1, 1) = "0" Then
                        usersorevhist = False
                    Else
                        If .Edit1.Text.Substring(.Edit1.Text.IndexOf("=") + 1, 1) = "1" Then
                            usersorevhist = True
                        End If
                    End If
                End If
            End If

            Try
                If .Edit1.Text.ToLower.Substring(0, 6) = "select" Then
                    Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daSQLcmd)
                    oCmd.CommandText = .Edit1.Text.Trim
                    daSQLcmd.SelectCommand = oCmd
                    TableNum = TableNum + 1
                    TableNam = "table" + TableNum.ToString.Trim
                    daSQLcmd.Fill(dsSQLcmd, TableNam)
                    Try
                        daSQLcmd.InsertCommand = cb.GetInsertCommand()
                        daSQLcmd.UpdateCommand = cb.GetUpdateCommand()
                        daSQLcmd.DeleteCommand = cb.GetDeleteCommand()
                    Catch ex As Exception
                        IsEditable = False
                        MsgBox("The Query either did not contain the table key or was to complex to create an editable data grid.  The results set will be displaied as Read Only", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                    End Try
                    .DataGrid1.Visible = True
                    If IsEditable Then
                        .DataGrid1.ReadOnly = False
                    Else
                        .DataGrid1.ReadOnly = True
                    End If
                    .DataGrid1.CaptionVisible = True
                    .DataGrid1.CaptionText = .Edit1.Text.Substring(.Edit1.Text.ToLower.IndexOf("from"), .Edit1.Text.Length - .Edit1.Text.ToLower.IndexOf("from"))
                    'If FirstTime Then
                    .DataGrid1.DataSource = dsSQLcmd
                    .DataGrid1.DataMember = TableNam
                    Dim ts1 As New DataGridTableStyle
                    ts1.MappingName = TableNam
                    Dim myDataCol0 As New DataGridTextBoxColumn
                    Dim z As Integer = 0
                    Dim FontFactor As Integer = .Edit1.Font.Size
                    Try
                        For z = 0 To dsSQLcmd.Tables(TableNam).Columns.Count - 1
                            ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                            ts1.GridColumnStyles.Item(z).HeaderText = dsSQLcmd.Tables(TableNam).Columns.Item(z).ColumnName
                            ts1.GridColumnStyles.Item(z).MappingName = dsSQLcmd.Tables(TableNam).Columns.Item(z).ColumnName
                            If dsSQLcmd.Tables(TableNam).Columns.Item(z).DataType.ToString = "System.DateTime" Then
                                ts1.GridColumnStyles.Item(z).Width = 8 * FontFactor
                            ElseIf dsSQLcmd.Tables(TableNam).Columns.Item(z).DataType.ToString = "System.Int32" Or _
                                   dsSQLcmd.Tables(TableNam).Columns.Item(z).DataType.ToString = "System.Double" Then
                                ts1.GridColumnStyles.Item(z).Width = IIf(dsSQLcmd.Tables(TableNam).Columns.Item(z).ColumnName.Length > 8, _
                                                                         dsSQLcmd.Tables(TableNam).Columns.Item(z).ColumnName.Length, _
                                                                         8) _
                                                                    * FontFactor
                            ElseIf dsSQLcmd.Tables(TableNam).Columns.Item(z).DataType.ToString = "System.Boolean" Then
                                ts1.GridColumnStyles.Item(z).Width = IIf(dsSQLcmd.Tables(TableNam).Columns.Item(z).ColumnName.Length > 4, _
                                                                         dsSQLcmd.Tables(TableNam).Columns.Item(z).ColumnName.Length, _
                                                                         4) _
                                                                    * FontFactor
                            ElseIf dsSQLcmd.Tables(TableNam).Columns.Item(z).DataType.ToString = "System.Byte[]" Then
                                ts1.GridColumnStyles.Item(z).Width = 8 * FontFactor 'dsSQLcmd.Tables(TableNam).Columns.Item(z).ColumnNa.Length * FontFactor
                            Else
                                ts1.GridColumnStyles.Item(z).Width = IIf(dsSQLcmd.Tables(TableNam).Columns.Item(z).ColumnName.Length > _
                                                                         dsSQLcmd.Tables(TableNam).Rows(0)(z).length, _
                                                                         dsSQLcmd.Tables(TableNam).Columns.Item(z).ColumnName.Length, _
                                                                         dsSQLcmd.Tables(TableNam).Rows(0)(z).length) _
                                                                    * FontFactor
                            End If
                            ts1.GridColumnStyles.Item(z).NullText = String.Empty
                        Next
                        ts1.GridColumnStyles.Add(myDataCol0)
                        .DataGrid1.TableStyles.Add(ts1)
                    Catch ex As Exception
                        MsgBox("Error encountered: " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                    End Try
                    Dim cm As CurrencyManager = DirectCast(.BindingContext(.DataGrid1.DataSource, .DataGrid1.DataMember), CurrencyManager)
                    cm.Refresh()
                    .DataGrid1.Refresh()

                ElseIf .Edit1.Text.ToLower.Substring(0, 6) = "update" Or .Edit1.Text.ToLower.Substring(0, 6) = "delete" Then
                    Dim oAdapt As New OdbcCommand(.Edit1.Text.Trim, oConnection)
                    oAdapt.Transaction = oTrans
                    Dim ReturnVal As Integer
                    Try
                        ReturnVal = oAdapt.ExecuteNonQuery()
                        MsgBox("Query completed sucessfully. " + ReturnVal.ToString.Trim + IIf(ReturnVal = 1, " row affected", " rows affected"), MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Execution Sucessful")
                    Catch ex As Exception
                        MsgBox("The query returned an error.  0 rows affected. " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                    End Try
                End If
            Catch ex As Exception
                MsgBox("Error encountered: " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
            End Try
        End With 'oSqlCommand
        '        'on error flyingfig=.f.
        '           result=oConnection.Execute(thisform.Edit1.value,@changecount)
        '            on error &holderr
        '            For Each Error In oConnection.Errors
        '                if error.number<>0
        '                    elog=elog+Error.Description+transform(Error.Number)+chr(13)+chr(10)
        '            End If
        '            Next Error
        '        If "" <> elog Then
        '            timedmessage(elog)
        '            elog = ""
        '        Else
        '            If Type("result.eof") = "L" Then
        '                If vers(5) >= 700 Then
        '                    clear(resource(sys(2023) + "\RESULT.HTM"))
        '                    Erase (sys(2023) + "\RESULT.HTM")

        '      otherway=.f.
        '      hlder=on("error")
        '      on Error otherway=.t.
        '                    result.Save(sys(2023) + "\RESULT.HTM", adPersistXML)
        '                    If .not.otherway Then
        '                        XMLToCursor(FILETOSTR(sys(2023) + "\RESULT.HTM"), "__wwXMLBanners", 12)
        '                        If .not.otherway Then
        '                            BROWSE(NOMODIFY)
        '                        End If
        '                    End If
        '      on Error &hlder
        '                    If otherway Then
        '                        thisform.otherbrowse(Trim(thisform.Edit1.value))
        '                    End If
        '                    use()
        '                Else
        '                    clear(resource(sys(2023) + "\RESULT.HTM"))
        '                    Erase (sys(2023) + "\RESULT.HTM")
        '                    result.Save(sys(2023) + "\RESULT.HTM", adPersistXML)
        '                    modify(File(sys(2023) + "\RESULT.HTM"))
        '                End If
        '                result.close()
        '            Else
        '                If changecount = 1 Then
        '                    timedmessage(LTrim(Str(changecount)) + " record affected")
        '                Else
        '                    timedmessage(LTrim(Str(changecount)) + " records affected")
        '                End If
        '            End If
        '            result = ""
        '            release(result)
        'do dropconn
        'endif
        '*!*	oConnection.Close
        '*!*	oConnection=""
        '*!*	release oConnection



        '        MyBase.OnOkClick(e)
        HaveDisplayedData = True
        FirstTime = False
    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            oSqlCommand.BindingContext(dsSQLcmd.Tables(TableNam)).EndCurrentEdit()
            daSQLcmd.Update(dsSQLcmd.Tables(TableNam))
        Catch ex As Exception

        End Try
        Dim UserSaid As MsgBoxResult
        UserSaid = MsgBox("Do you want to save any data changes you made this session?", MsgBoxStyle.Question + MsgBoxStyle.YesNo, "Save Changes?")
        If UserSaid = MsgBoxResult.Yes Then
            oTrans.Commit()
        Else
            oTrans.Rollback()
        End If
        dsSQLcmd.Clear()
        dsSQLcmd.Dispose()
        dsSQLcmd = Nothing
        daSQLcmd.Dispose()
        daSQLcmd = Nothing

    End Sub 'ActionOnCancelClick

    Friend Sub ActionOn_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        If HaveDisplayedData Then
            oSqlCommand.BindingContext(dsSQLcmd.Tables(TableNam)).EndCurrentEdit()
            daSQLcmd.Update(dsSQLcmd.Tables(TableNam))
        End If

    End Sub 'ActionOnEdit1_GotFocus

    Friend Sub ActionOn_Command3_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        If oSqlCommand.Text1.Text.ToLower = "playback" Then
            Dim adPersistXML As Integer = 1
            Dim ChangeCount As Integer = 0
            Try
                Dim oAdapt As New OdbcCommand(oSqlCommand.Edit1.Text.Trim, oConnection)
                oAdapt.Transaction = oTrans
                Dim ReturnVal As Integer
                Try
                    ReturnVal = oAdapt.ExecuteNonQuery()
                    MsgBox("Query completed sucessfully. " + ReturnVal.ToString.Trim + IIf(ReturnVal = 1, " row affected", " rows affected"), MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Execution Sucessful")
                Catch ex As Exception
                    MsgBox("The query returned an error.  0 rows affected. " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                End Try
                'strtofile(result.fields(0).value, addbs(sys(2023)) + "recording.wav")
                'SET Bell TO addbs(sys(2023))+"recording.wav"
                '?? CHR(7)
            Catch ex As Exception
                MsgBox("Error : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            'strtofile(result.fields(0).value, addbs(sys(2023)) + "recording.wav")
        Else
            Dim File2BinaryForm As File2Binary
            File2BinaryForm.ShowDialog()
        End If

    End Sub 'ActionOnCommand3_Click

    Friend Sub ActionOn_Command2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim adPersistXML As Integer = 1
        Dim ChangeCount As Integer = 0
        MsgBox("Sorry, this function is not yet implimented", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
        'holderr=on("error")
        'on error flyingfig=.f.
        'result=oConnection.Execute(thisform.Edit1.value,@changecount)
        '        result = CreateObject("ADODB.RecordSet")
        '        result.activeconnection = oConnection
        '        result.open(thisform.Edit1.value, , 1, 3)
        'on error &holderr
        'For Each Error In oConnection.Errors
        '  if error.number<>0
        '    elog=elog+Error.Description+transform(Error.Number)+chr(13)+chr(10)
        '            End If
        'Next Error
        '        If "" <> elog Then
        '            timedmessage(elog)
        '            elog = ""
        '        Else
        '            If Type("result.eof") = "L" Then
        '                tablename = Trim(subs(thisform.Edit1.value, at(" from ", lower(thisform.Edit1.value)) + 6))
        '                If at(" ", tablename) > 0 Then
        '                    tablename = subs(tablename, 1, at(" ", tablename) - 1)
        '                End If
        '                mykeyrow = ascan(tablenames, upper(tablename))
        '                If mykeyrow > 0 Then
        '      mykey=tablekeys[mykeyrow]
        '                End If
        '                If upper(Trim(thisform.text1.Value)) = "UPDATE" Then
        '                    Do While .not.result.eof
        '        insstr='UPDATE '+TableName+' SET '
        '        endstr=')'
        '                        For z = 0 To result.Fields.count - 1
        '                            If isnull(result.fields(z).value) Then
        '                                valval = ""
        '                            Else
        '                                valval = result.fields(z).value
        '                            End If
        '                            wherestr = ""
        '          do case
        '          case result.fields(z).name="timestamp_column"
        '          case mykeyrow>0 and upper(result.fields(z).name)==mykey
        '                                wherestr = " WHERE " + result.fields(z).name + "=" + LTrim(Str(valval))
        '          case z=result.Fields.count-1 .and. ""=wherestr
        '                                valstr = "'" + Trim(transform(valval)) + "'"
        '                                wherestr = " WHERE " + result.fields(z).name + "=" + valstr
        '          case result.fields(z).type=205
        '                                If isnull(result.fields(z).value) Then
        '              valstr='0x'
        '                                Else
        '                                    valstr = binarystringtohex(result.fields(z).value)
        '                                End If
        '                                insstr = insstr + result.fields(z).name + "=" + valstr + ", "
        '          case vartype(valval)$"IDN"
        '                                valstr = LTrim(Str(valval))
        '                                insstr = insstr + result.fields(z).name + "=" + valstr + ", "
        '          case vartype(valval)$"L"
        '            valstr=iif(valval,'1','0')
        '                                insstr = insstr + result.fields(z).name + "=" + valstr + ", "
        '                                otherwise()
        '                                valstr = "'" + strtran(Trim(transform(valval)), "'", "''") + "'"
        '                                insstr = insstr + result.fields(z).name + "=" + valstr + ", "
        '                                endcase()
        '        next
        '                        bigstr = subs(insstr, 1, Len(insstr) - 2) + wherestr
        '                        slices = 1 + Int(Len(bigstr) / 240)
        '                        For z = 0 To slices - 1
        '                            If z = 0 Then
        '            strtofile('tq="'+subs(bigstr,1+(z*240),240)+'"'+chr(13)+chr(10),"code.out",1)
        '                            Else
        '            strtofile('tq=tq+"'+subs(bigstr,1+(z*240),240)+'"'+chr(13)+chr(10),"code.out",1)
        '                            End If
        '                        Next
        '                        strtofile("oConnection.Execute(tq)" + Chr(13) + Chr(10), "code.out", 1)
        '                        result.MoveNext()
        '                        enddo()
        '    else
        '                        Do While .not.result.eof
        '        insstr='INSERT '+TableName+' ('
        '                            valstr = ") VALUES ("
        '        endstr=')'
        '                            For z = 0 To result.Fields.count - 1
        '                                If isnull(result.fields(z).value) Then
        '                                    valval = ""
        '                                Else
        '                                    valval = result.fields(z).value
        '                                End If
        '          do case
        '          case result.fields(z).name="timestamp_column"
        '          case mykeyrow>0 and upper(result.fields(z).name)==mykey
        '                                    insstr = insstr + result.fields(z).name + ", "
        '            valstr=valstr+'"+ltrim(str(getakey("'+upper(tablename)+'")))+", '
        '          case result.fields(z).type=205 &&.or. (upper(TableName)="SYSINFO" .and. upper(result.fields(z).name)="PERMIS")
        '                                    insstr = insstr + result.fields(z).name + ", "
        '                                    If isnull(result.fields(z).value) Then
        '              valstr=valstr+'0x, '
        '                                    Else
        '              valstr=valstr+binarystringtohex(result.fields(z).value)+', '
        '                                    End If
        '          case vartype(valval)$"IDN"
        '                                    insstr = insstr + result.fields(z).name + ", "
        '                                    valstr = valstr + Str(valval) + ", "
        '          case vartype(valval)$"L"
        '                                    insstr = insstr + result.fields(z).name + ", "
        '            valstr=valstr+iif(valval,'1','0')+", "
        '                                    otherwise()
        '                                    insstr = insstr + result.fields(z).name + ", "
        '                                    valstr = valstr + "'" + strtran(Trim(transform(valval)), "'", "''") + "', "
        '                                    endcase()
        '        next
        '                            insstr = subs(insstr, 1, Len(insstr) - 2)
        '                            valstr = subs(valstr, 1, Len(valstr) - 2)
        '                            bigstr = insstr + valstr + endstr
        '                            slices = 1 + Int(Len(bigstr) / 240)
        '                            For z = 0 To slices - 1
        '                                If z = 0 Then
        '            strtofile('tq="'+subs(bigstr,1+(z*240),240)+'"'+chr(13)+chr(10),"code.out",1)
        '                                Else
        '            strtofile('tq=tq+"'+subs(bigstr,1+(z*240),240)+'"'+chr(13)+chr(10),"code.out",1)
        '                                End If
        '                            Next
        '                            strtofile("oConnection.Execute(tq)" + Chr(13) + Chr(10), "code.out", 1)
        '                            result.MoveNext()
        '                            enddo()
        '    endif
        '                result.close()
        '            Else
        '                If ChangeCount = 1 Then
        '                    timedmessage(LTrim(Str(ChangeCount)) + " record affected")
        '                Else
        '                    timedmessage(LTrim(Str(ChangeCount)) + " records affected")
        '                End If
        '            End If
        '        End If
        '        result = ""
        '        release(result)

    End Sub 'ActionOnCommand2_Click

End Class
