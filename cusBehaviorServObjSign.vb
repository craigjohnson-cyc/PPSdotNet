Public Class cusBehaviorServObjSign

    Friend ServObjSignForm As Object

    Friend Sub ActionOnServObjSign_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        ServObjSignForm = PPSmain.ServObjSign

        With ServObjSignForm
            If mblocksign Then
                .Command2.Text = "Save and Sign"
                .Text = "Sign Service Objectives and Time Slip Notes"
                .Label1.Text = "With this electronic signature I certify that the " + ServObjForm.notestosigncount.ToString.Trim + " Service Objective notes and/or Time Slip entries I have just written are accurate and free of intentional falsehoods as of " + Now + "."
            Else
                .Label1.Text = "With this electronic signature I certify that the Service Objective note below is accurate and free of intentional falsehoods as of " + Now + "."
            End If
            .Command2.Enabled = False
            .Text1.Focus()
        End With 'ServObjSignForm

    End Sub 'ActionOnServObjSign_Load

    Friend Sub ActionOnCommand1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        ServObjSignForm.Close()

    End Sub 'ActionOnCommand1_Click

    Friend Sub ActionOnCommand2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        '        local(keytoupdate, mrevmark, didwhine, z, binstr, ct, hexresult, retval, zo)
        '        Try  ' if from servobj form
        '            If ihaveakeyset() Then
        '                If mblocksign Then
        '                    For z = 1 To .notestosigncount
        '                        siglen = getsignaturelength()
        '                        sigtobe = Space(siglen)
        '          ranok2=signdocument(.notestosignray[z,2],len(.notestosignray[z,2]),@sigtobe)
        '                        msign = binarystringtohex(sigtobe)
        '                        .deferredupdatecount = .deferredupdatecount + 1
        '          declare .deferredupdates[.deferredupdatecount]
        '          if .notestosignray[z,3]="SERVOBJ"
        '                            sofound = False
        '                            For i = 1 To alen(.pageframe1.page1.gsel1.dataray, 1)
        '              if .pageframe1.page1.gsel1.dataray[i,alen(.pageframe1.page1.gsel1.dataray,2)]=.notestosignray[z,1]
        '                                    sofound = True
        '                exit
        '                                End If
        '                            Next
        '                            If sofound Then
        '              if ""=trim(.pageframe1.page1.gsel1.dataray[i,4])
        '                                    sostate = "Original - Signed"
        '                                Else
        '                if "Original"$.pageframe1.page1.gsel1.dataray[i,4]
        '                                        sostate = "Original - Signed"
        '                                    Else
        '                  if "Revision"$.pageframe1.page1.gsel1.dataray[i,4]
        '                                            sostate = "Revision - Signed"
        '                                        End If
        '                                    End If
        '                                End If
        '                            Else
        '                                sostate = "Original - Signed"
        '                            End If
        '            .deferredupdates[.deferredupdatecount]="UPDATE SERVOBJ SET SIGNATURE='"+msign+"', SO_STATE='"+sostate+"' WHERE SERVOBJ_KEY="+ltrim(str(.notestosignray[z,1]))
        '                        Else
        '                            tsfound = False
        '                            For i = 1 To alen(.pageframe1.page2.gsel1.dataray, 1)
        '              if .pageframe1.page2.gsel1.dataray[i,alen(.pageframe1.page2.gsel1.dataray,2)]=.notestosignray[z,1]
        '                                    tsfound = True
        '                exit
        '                                End If
        '                            Next
        '                            If tsfound Then
        '              if ""=trim(.pageframe1.page2.gsel1.dataray[i,2])
        '                                    tsstate = "Original - Signed"
        '                                Else
        '                if "Original"$.pageframe1.page2.gsel1.dataray[i,2]
        '                                        tsstate = "Original - Signed"
        '                                    Else
        '                  if "Revision"$.pageframe1.page2.gsel1.dataray[i,2]
        '                                            tsstate = "Revision - Signed"
        '                                        End If
        '                                    End If
        '                                End If
        '                            Else
        '                                tsstate = "Original - Signed"
        '                            End If
        '            .deferredupdates[.deferredupdatecount]="UPDATE TODOTIMESLIP SET SIGNATURE='"+msign+"', TS_STATUS='"+tsstate+"' WHERE TIMESLIP_KEY="+ltrim(str(.notestosignray[z,1]))
        '                        End If
        '                    Next
        '                Else
        '                    siglen = getsignaturelength()
        '                    sigtobe = Space(siglen)
        '*!*        if .moniker="form_servobj"
        '          ranok2=signdocument(.pageframe1.page1.gsel1.dataray[.pageframe1.page1.gsel1.list.listindex,14],len(.pageframe1.page1.gsel1.dataray[.pageframe1.page1.gsel1.list.listindex,14]),@sigtobe)
        '          .pageframe1.page1.gsel1.dataray[.pageframe1.page1.gsel1.list.listindex,23]=binarystringtohex(sigtobe)
        '*          .pageframe1.page1.label5.caption="Signed By"
        '*!*	        else
        '*!*	          ranok2=signdocument(.pageframe1.page1.gsel1.dataray[.pageframe1.page1.gsel1.list.listindex,12],len(.pageframe1.page1.gsel1.dataray[.pageframe1.page1.gsel1.list.listindex,12]),@sigtobe)
        '*!*	          .pageframe1.page1.gsel1.dataray[.pageframe1.page1.gsel1.list.listindex,24]=binarystringtohex(sigtobe)
        '*!*	        endif
        '                End If
        '            Else
        '                If mblocksign And .notestosigncount > 1 Then
        '                    timedmessage("No key set available for " + Trim(userfirst) + Trim(" " + usermiddle) + " " + Trim(userlast) + ".  Notes will not be electronically signed.")
        '                Else
        '                    timedmessage("No key set available for " + Trim(userfirst) + Trim(" " + usermiddle) + " " + Trim(userlast) + ".  Note will not be electronically signed.")
        '                End If
        '            End If
        '            endwith()

        '        Catch ex As Exception

        '        End Try
        '        If VarType(ServObjForm) = "O" Then
        '            With ServObjForm
        'else
        '                If VarType(ToDoForm) = "O" Then
        '                    With ToDoForm
        '                        If ihaveakeyset() Then
        '                            If mblocksign Then
        '                                For z = 1 To .notestosigncount
        '                                    siglen = getsignaturelength()
        '                                    sigtobe = Space(siglen)
        '            ranok2=signdocument(.notestosignray[z,2],len(.notestosignray[z,2]),@sigtobe)
        '                                    msign = binarystringtohex(sigtobe)
        '                                    .deferredupdatecount = .deferredupdatecount + 1
        '            declare .deferredupdates[.deferredupdatecount]
        '            if .notestosignray[z,3]="SERVOBJ"
        '              .deferredupdates[.deferredupdatecount]="UPDATE SERVOBJ SET SIGNATURE='"+msign+"' WHERE SERVOBJ_KEY="+ltrim(str(.notestosignray[z,1]))
        '                                    Else
        '              .deferredupdates[.deferredupdatecount]="UPDATE TODOTIMESLIP SET SIGNATURE='"+msign+"' WHERE TIMESLIP_KEY="+ltrim(str(.notestosignray[z,1]))
        '                                    End If
        '                                Next
        '                            Else
        '                                siglen = getsignaturelength()
        '                                sigtobe = Space(siglen)
        '*!*          if .moniker="form_todolist"
        '            ranok2=signdocument(.pageframe1.page1.gsel1.dataray[.pageframe1.page1.gsel1.list.listindex,12],len(.pageframe1.page1.gsel1.dataray[.pageframe1.page1.gsel1.list.listindex,12]),@sigtobe)
        '            .pageframe1.page1.gsel1.dataray[.pageframe1.page1.gsel1.list.listindex,24]=binarystringtohex(sigtobe)
        '*          .pageframe1.page1.label5.caption="Signed By"
        '*!*	          else
        '*!*	            ranok2=signdocument(.pageframe1.page1.gsel1.dataray[.pageframe1.page1.gsel1.list.listindex,14],len(.pageframe1.page1.gsel1.dataray[.pageframe1.page1.gsel1.list.listindex,14]),@sigtobe)
        '*!*	            .pageframe1.page1.gsel1.dataray[.pageframe1.page1.gsel1.list.listindex,23]=binarystringtohex(sigtobe)
        '*!*	          endif
        '                            End If
        '                        Else
        '                            If mblocksign And .notestosigncount > 1 Then
        '                                timedmessage("No key set available for " + Trim(userfirst) + Trim(" " + usermiddle) + " " + Trim(userlast) + ".  Notes will not be electronically signed.")
        '                            Else
        '                                timedmessage("No key set available for " + Trim(userfirst) + Trim(" " + usermiddle) + " " + Trim(userlast) + ".  Note will not be electronically signed.")
        '                            End If
        '                        End If
        '                        endwith()
        '  endif
        'endif
        '        thisform.release()

    End Sub 'ActionOnCommand2_Click


End Class
