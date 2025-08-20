Imports System.Data.Odbc
Imports System.IO
Module RestraintDebriefing
    Public Sub ResDebrf(ByRef WhereClause As String)
        Dim da_Behavior As New OdbcDataAdapter
        Dim ds_Behavior As New DataSet
        Dim Behavior_Connection As New OdbcConnection(strconn)
        Dim Behavior_Cmd As OdbcCommand
        Dim oWord As Object
        Dim GotWord As Boolean = True
        Dim CurrTable As Integer
        Try
            oWord = CreateObject("Word.Application")
            GotWord = True
        Catch ex As Exception
            GotWord = False
        End Try
        If GotWord Then
            With oWord
                .documents.add()
                .visible = True
                .windowstate = wdWindowStateMaximize
                .activewindow.displayscreentips = 0
                .activewindow.view.showfieldcodes = 0
                .options.printfieldcodes = 0
                .activewindow.activepane.displayrulers = 0
                If .Assistant.Visible Then
                    .Assistant.Visible = False
                End If
                If .Assistant.Visible Then
                    .Assistant.Visible = False
                End If
                .selection.pagesetup.leftmargin = 36 'InchesToPoints(0.5)
                .selection.pagesetup.rightmargin = 36 'InchesToPoints(0.5)
                .selection.pagesetup.topmargin = 36 'InchesToPoints(0.5)
                .selection.pagesetup.bottommargin = 36 'InchesToPoints(0.5)
                CurrTable = 0
                Try
                    Behavior_Connection.Open()
                    Behavior_Cmd = Behavior_Connection.CreateCommand
                Catch ex As Exception
                    MsgBox("Error:  Unable to open connection for Restraint Debrifing report" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                End Try
                ' 0. beganupon                 
                ' 1. breplpln_key 
                ' 2. btarget_key 
                ' 3. ceasedupon                
                ' 4. client_key  
                ' 5. countt      
                ' 6. datetime                                               
                ' 7. durationmn                                            
                ' 8. firstrep_key 
                ' 9. hyponumber 
                '10. isreplfor 
                '11. location                  
                '12. notes                                                                                                                                                                                                                                                            
                '13. precondit                                                                                                                                                                                                                                                        
                '14. reducincr 
                '15. reportedby                
                '16. sampling 
                '17. type                                                         
                '18. timestamp_column   
                '19. behavior_key 
                '20. ai_key      
                '21. incidentno 
                '22. target_key 
                '23. addinfo1                                 
                '24. addinfo2                                 
                '25. addinfo3                                 
                '26. addinfo4                                 
                '27. addinfo5                                 
                '28. addinfo6                                 
                '29. voice_note                                                                                                                                                                                                                                                       
                '30. lenobserve                                            
                '31. category                       
                '32. clientno     
                '33. location                  
                '34. lname            
                '35. mname
                '36. fname 

                Dim oq As String = "select behavior.*, clients.clientno, clients.location, clients.lname, clients.mname, clients.fname from behavior left outer join clients on clients.client_key=behavior.client_key, sysinfo"
                oq = oq.ToUpper
                Dim oqw As String = ""
                Dim oord As String = " order by clients.lname, clients.fname, clients.mname, behavior.client_key"
                oord = oord.ToUpper
                If "" = oqw Then
                    oqw = WhereClause.ToUpper
                Else
                    If "" = WhereClause Then
                    Else
                        oqw = oqw + WhereClause.Replace("WHERE ", "AND ")
                    End If
                End If
                Dim oquery As String = oq + oqw + oord
                Try
                    Behavior_Cmd.CommandText = oquery
                    da_Behavior.SelectCommand = Behavior_Cmd
                    da_Behavior.Fill(ds_Behavior, "Behavior")
                Catch ex As Exception
                    MsgBox("The SQL statement returned an error code.  Common reasons for this are insufficient rights, an invalid entry in Additional Conditions, modifications to the Query2Run field of the PPSRepo table, or required fields being removed from the table " + Chr(13) + Chr(10) + Chr(13) + Chr(10) + oquery.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                If ds_Behavior.Tables(0).Rows.Count > 0 Then
                    Dim ktr As Integer
                    For ktr = 0 To ds_Behavior.Tables(0).Rows.Count - 1 'Do While Not oBehavior.eof
                        If CurrTable > 0 Then
                            .selection.insertbreak(wdPageBreak)
                        End If
                        .selection.paragraphformat.alignment = wdAlignParagraphCenter
                        CurrTable = CurrTable + 1
                        '** Title
                        .selection.font.name = "Arial"
                        .selection.font.size = 18
                        .selection.font.bold = 1
                        .selection.paragraphformat.alignment = wdAlignParagraphCenter
                        .selection.typetext("WOODWARD RESOURCE CENTER")
                        .selection.typeparagraph()
                        .selection.typetext("RESTRAINT DEBRIEFING REPORT")
                        .selection.typeparagraph()
                        .selection.paragraphformat.alignment = wdAlignParagraphLeft
                        .selection.typeparagraph()
                        '** Client Name
                        .selection.font.size = 12
                        .selection.font.bold = -1
                        .selection.typetext("Name: ")
                        .selection.font.bold = 0
                        .selection.typetext(ds_Behavior.Tables(0).Rows(ktr)(36).trim + IIf(ds_Behavior.Tables(0).Rows(ktr)(35).Trim Is Nothing, "", " ") + ds_Behavior.Tables(0).Rows(ktr)(35).trim + " " + ds_Behavior.Tables(0).Rows(ktr)(34).trim)
                        '** Client Number
                        .selection.font.bold = 1
                        .selection.typetext("  Client Number: ")
                        .selection.font.bold = 0
                        .selection.typetext(ds_Behavior.Tables(0).Rows(ktr)(32).Trim)
                        '** House (Client.Location)
                        .selection.font.bold = 1
                        .selection.typetext("  House: ")
                        .selection.font.bold = 0
                        .selection.typetext(ds_Behavior.Tables(0).Rows(ktr)(33).Trim)
                        .selection.typeparagraph()
                        .selection.typeparagraph()
                        '** Date of occurrence
                        .selection.font.bold = 1
                        .selection.typetext("Date: ")
                        .selection.font.bold = 0
                        .selection.typetext(ds_Behavior.Tables(0).Rows(ktr)(6).ToShortDateString)
                        '** Time of occurrence
                        .selection.font.bold = 1
                        .selection.typetext("  Time: ")
                        .selection.font.bold = 0
                        .selection.typetext(ds_Behavior.Tables(0).Rows(ktr)(6).ToShortTimeString)
                        .selection.font.bold = 1
                        '** Class Type
                        .selection.typetext("  Class: ")
                        .selection.font.bold = 0
                        .selection.typetext(ds_Behavior.Tables(0).Rows(ktr)().trim'(oBehavior.Fields("classtype").value))
                        .selection.typeparagraph()
                        .selection.typeparagraph()
                        '** Restraints Used
                        .selection.font.bold = 1
                        .selection.typetext("Type of Restraint(s): ")
                        .selection.font.bold = 0
                        .activedocument.tables.add(.selection.range, 1, 1) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                        .activedocument.tables.item(CurrTable).borders(wdBorderTop).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderLeft).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderBottom).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderRight).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderVertical).linestyle = wdLineStyleNone
                        .selection.typetext(alltrim(oBehavior.Fields("restraints").value))
                        .selection.movedown(wdLine, 2)
                        .selection.typeparagraph()
                        '** Cause
                        .selection.font.bold = 1
                        .selection.typetext("Cause: ")
                        .activedocument.tables.add(.selection.range, 1, 1) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                        .activedocument.tables.item(CurrTable).borders(wdBorderTop).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderLeft).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderBottom).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderRight).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderVertical).linestyle = wdLineStyleNone
                        .selection.font.bold = 0
                        .selection.typetext(alltrim(oBehavior.Fields("cause").value))
                        .selection.movedown(wdLine, 2)
                        .selection.typeparagraph()
                        '** Duration
                        .selection.font.bold = 1
                        .selection.typetext("Duration: ")
                        .activedocument.tables.add(.selection.range, 1, 1) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                        .activedocument.tables.item(CurrTable).borders(wdBorderTop).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderLeft).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderBottom).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderRight).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderVertical).linestyle = wdLineStyleNone
                        .selection.font.bold = 0
                        .selection.typetext(IIf(ds_Behavior.Tables(0).Rows(ktr)(7) <> 0, ds_Behavior.Tables(0).Rows(ktr)(7).ToString.Trim, ""))
                        .selection.movedown(wdLine, 2)
                        .selection.typeparagraph()
                        '** Staff Involved
                        .selection.font.bold = 1
                        .selection.typetext("Staff Involved in the Restraint: ")
                        .activedocument.tables.add(.selection.range, 1, 1) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                        .activedocument.tables.item(CurrTable).borders(wdBorderTop).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderLeft).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderBottom).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderRight).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderVertical).linestyle = wdLineStyleNone
                        .selection.font.bold = 0
                        .selection.typetext(alltrim(oBehavior.Fields("whatstaff").value))
                        .selection.movedown(wdLine, 2)
                        .selection.typeparagraph()
                        '** What Happened
                        .selection.font.bold = 1
                        .selection.typetext("What Happened Prior to the Incident: ")
                        .activedocument.tables.add(.selection.range, 1, 1) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                        .activedocument.tables.item(CurrTable).borders(wdBorderTop).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderLeft).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderBottom).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderRight).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderVertical).linestyle = wdLineStyleNone
                        .selection.font.bold = 0
                        .selection.typetext(alltrim(oBehavior.Fields("whatprior").value))
                        .selection.movedown(wdLine, 2)
                        .selection.typeparagraph()
                        '** Alternative Strategies Utilized
                        .selection.font.bold = 1
                        .selection.typetext("Alternative Strategies Utilized: ")
                        .activedocument.tables.add(.selection.range, 1, 1) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                        .activedocument.tables.item(CurrTable).borders(wdBorderTop).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderLeft).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderBottom).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderRight).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderVertical).linestyle = wdLineStyleNone
                        .selection.font.bold = 0
                        .selection.typetext(alltrim(oBehavior.Fields("altstratgy").value))
                        .selection.movedown(wdLine, 2)
                        .selection.typeparagraph()
                        '** Environmental Factors
                        .selection.font.bold = 1
                        .selection.typetext("Environmental Factors:")
                        .activedocument.tables.add(.selection.range, 1, 1) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                        .activedocument.tables.item(CurrTable).borders(wdBorderTop).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderLeft).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderBottom).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderRight).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderVertical).linestyle = wdLineStyleNone
                        .selection.font.bold = 0
                        .selection.typetext(alltrim(oBehavior.Fields("envfactors").value))
                        .selection.movedown(wdLine, 2)
                        .selection.typeparagraph()
                        '** Staffing Factors
                        .selection.font.bold = 1
                        .selection.typetext("Staffing Factors:")
                        .activedocument.tables.add(.selection.range, 1, 1) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                        .activedocument.tables.item(CurrTable).borders(wdBorderTop).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderLeft).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderBottom).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderRight).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderVertical).linestyle = wdLineStyleNone
                        .selection.font.bold = 0
                        .selection.typetext(alltrim(oBehavior.Fields("stafactors").value))
                        .selection.movedown(wdLine, 2)
                        .selection.typeparagraph()
                        '** Comments:
                        .selection.font.bold = 1
                        .selection.typetext("Comments: ")
                        .activedocument.tables.add(.selection.range, 1, 1) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                        .activedocument.tables.item(CurrTable).borders(wdBorderTop).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderLeft).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderBottom).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderRight).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderVertical).linestyle = wdLineStyleNone
                        .selection.font.bold = 0
                        .selection.typetext(alltrim(oBehavior.Fields("rscomments").value))
                        .selection.movedown(wdLine, 2)
                        .selection.typeparagraph()
                        '** Person Completing Restraint Debriefing Report
                        .selection.font.bold = 1
                        .selection.typetext("Person Completing Restraint Debriefing Report: ")
                        .activedocument.tables.add(.selection.range, 1, 1) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                        .activedocument.tables.item(CurrTable).borders(wdBorderTop).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderLeft).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderBottom).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderRight).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderVertical).linestyle = wdLineStyleNone
                        .selection.font.bold = 0
                        .selection.typetext(alltrim(oBehavior.Fields("whodidrepo").value))
                        .selection.movedown(wdLine, 2)
                        .selection.typeparagraph()
                        '** Condition Statement
                        .selection.font.bold = 1
                        .selection.typetext("Condition Statement: ")
                        .activedocument.tables.add(.selection.range, 1, 1) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                        .activedocument.tables.item(CurrTable).borders(wdBorderTop).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderLeft).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderBottom).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderRight).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderVertical).linestyle = wdLineStyleNone
                        .selection.font.bold = 0
                        .selection.typetext(alltrim(oBehavior.Fields("condition").value))
                        .selection.movedown(wdLine, 2)
                        .selection.typeparagraph()
                        '** TPM/RTS - Nurse:
                        .selection.font.bold = 1
                        .selection.typetext("TPM/RTS:_____________________ Nurse:_____________________")
                        .selection.typeparagraph()
                        .selection.font.size = 9
                        .selection.typetext("                           Initial, Date, Time                                           Initial, Date, Time")
                        .selection.font.size = 12
                        .selection.font.bold = 0
                        .selection.typeparagraph()
                        .selection.typeparagraph()
                        '** IDT Debriefing
                        .selection.font.bold = 1
                        .selection.typetext("IDT Debriefing, New Ideas and Follow-up: ")
                        .activedocument.tables.add(.selection.range, 1, 1) ' Range:=Selection.Range, NumRows:=1, NumColumns:= 2, DefaultTableBehavior:=wdWord9TableBehavior, AutoFitBehavior:= wdAutoFitFixed
                        .activedocument.tables.item(CurrTable).borders(wdBorderTop).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderLeft).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderBottom).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderRight).linestyle = wdLineStyleNone
                        .activedocument.tables.item(CurrTable).borders(wdBorderVertical).linestyle = wdLineStyleNone
                        .selection.font.bold = 0
                        .selection.typetext(alltrim(oBehavior.Fields("idtnewflup").value))
                        .selection.movedown(wdLine, 2)
                        .selection.typeparagraph()
                        '** TPM Sig and Date
                        .selection.font.bold = 1
                        .selection.typetext("TPM:____________________________   Date:________________________")
                        .selection.typeparagraph()
                        '** Small Print
                        .selection.typeparagraph()
                        .selection.font.size = 6
                        .selection.font.bold = 0
                        .selection.typetext("4/18/01 1m")
                        .selection.typeparagraph()
                        .selection.typetext("477-2996w")
                        .selection.typeparagraph()
                        'oBehavior.MoveNext()
                    Next
                    Dim WordUpForm As New WordUp
                    WordUpForm.ShowDialog()
                    Try
                        oWord.Application.Quit(wdDoNotSaveChanges)
                    Catch ex As Exception
                    End Try
                    Try
                        oWord.dispose()
                    Catch ex As Exception
                    End Try
                End If
            End With
            Try
                Behavior_Connection.Close()
            Catch ex As Exception
            End Try
        End If
    End Sub
End Module
