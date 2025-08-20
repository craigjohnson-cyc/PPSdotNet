Public Class TimeSlipSign

    Private Sub TimeSlipSign_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        With Me
            If mblocksign Then
                .Button2.Text = "Save and Sign Timeslip Notes"
                .Text = "Sign Timeslip Notes"
                .Label1.Text = "With this electronic signature I certify that the " + NotesToSignCount.ToString.Trim + " timeslip notes I have just written are accurate and free of intentional falsehoods as of " + Now.ToString + "."
            Else
                .Label1.Text = "With this electronic signature I certify that the timeslip note below is accurate and free of intentional falsehoods as of " + Now.ToString + "."
            End If
            .Button2.Enabled = False
        End With
        Me.TextBox1.Focus()

    End Sub

    Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button2.Click
        'local(keytoupdate, mrevmark, didwhine, z)
        Dim KeyToUpdate, mRevMark, z As Integer
        Dim siglen As Integer
        Dim sigtobe As String
        Dim DidWhine As Boolean
        Dim ranok2 As Double
        If ppsActiveForm = "ServObj" Then
            With ServObjForm
                '          If ihaveakeyset() Then
                '              If mblocksign Then
                '                  For z = 1 To .notestosigncount
                '                      siglen = getsignaturelength()
                '                      sigtobe = Space(siglen)
                '                      ranok2 = signdocument(ServObj.NotesToSignRay(z).notes, ServObj.NotesToSignRay(z).notes.Length, sigtobe)
                '                      msign = binarystringtohex(sigtobe)
                '                      .deferredupdatecount = .deferredupdatecount + 1
                '    declare .deferredupdates[.deferredupdatecount]
                '    .deferredupdates[.deferredupdatecount]="UPDATE TODOLISTTIMESLIP SET SIGNATURE='"+msign+"' WHERE TIMESLIP_KEY="+ltrim(str(.notestosignray[z,1]))
                '                  Next
                '              Else
                '                  siglen = getsignaturelength()
                '                  sigtobe = Space(siglen)
                '                  If .moniker = "form_servobj" Then
                '    ranok2=signdocument(.pageframe1.page2.gsel1.dataray[.pageframe1.page2.gsel1.list.listindex,6],len(.pageframe1.page2.gsel1.dataray[.pageframe1.page2.gsel1.list.listindex,6]),@sigtobe)
                '    .pageframe1.page2.gsel1.dataray[.pageframe1.page2.gsel1.list.listindex,7]=binarystringtohex(sigtobe)
                '                      .pageframe1.page2.label5.caption = "Signed By"
                '                  Else
                '    ranok2=signdocument(.pageframe1.page2.gsel1.dataray[.pageframe1.page2.gsel1.list.listindex,6],len(.pageframe1.page2.gsel1.dataray[.pageframe1.page2.gsel1.list.listindex,6]),@sigtobe)
                '    .pageframe1.page2.gsel1.dataray[.pageframe1.page2.gsel1.list.listindex,7]=binarystringtohex(sigtobe)
                '                  End If
                '              End If
                '          Else
                'if mblocksign .and. .notestosigncount>1
                '                  timedmessage("No key set available for " + Trim(userfirst) + Trim(" " + usermiddle) + " " + Trim(userlast) + ".  Notes will not be electronically signed.")
                '              Else
                '                  timedmessage("No key set available for " + Trim(userfirst) + Trim(" " + usermiddle) + " " + Trim(userlast) + ".  Note will not be electronically signed.")
                '              End If
                '          End If
                '      End With
                '  Else
                '      If VarType(ToDoForm) = "O" Then
                '          With ToDoForm
                '              If ihaveakeyset() Then
                '                  If mblocksign Then
                '                      For z = 1 To .notestosigncount
                '                          siglen = getsignaturelength()
                '                          sigtobe = Space(siglen)
                '      ranok2=signdocument(.notestosignray[z,2],len(.notestosignray[z,2]),@sigtobe)
                '                          msign = binarystringtohex(sigtobe)
                '                          .deferredupdatecount = .deferredupdatecount + 1
                '      declare .deferredupdates[.deferredupdatecount]
                '      .deferredupdates[.deferredupdatecount]="UPDATE TODOLISTTIMESLIP SET SIGNATURE='"+msign+"' WHERE TIMESLIP_KEY="+ltrim(str(.notestosignray[z,1]))
                '                      Next
                '                  Else
                '                      siglen = getsignaturelength()
                '                      sigtobe = Space(siglen)
                '                      If .moniker = "form_todolist" Then
                '      ranok2=signdocument(.pageframe1.page2.gsel1.dataray[.pageframe1.page2.gsel1.list.listindex,6],len(.pageframe1.page2.gsel1.dataray[.pageframe1.page2.gsel1.list.listindex,6]),@sigtobe)
                '      .pageframe1.page2.gsel1.dataray[.pageframe1.page2.gsel1.list.listindex,7]=binarystringtohex(sigtobe)
                '                          .pageframe1.page2.label5.caption = "Signed By"
                '                      Else
                '      ranok2=signdocument(.pageframe1.page2.gsel1.dataray[.pageframe1.page2.gsel1.list.listindex,6],len(.pageframe1.page2.gsel1.dataray[.pageframe1.page2.gsel1.list.listindex,6]),@sigtobe)
                '      .pageframe1.page2.gsel1.dataray[.pageframe1.page2.gsel1.list.listindex,7]=binarystringtohex(sigtobe)
                '                      End If
                '                  End If
                '              Else
                '  if mblocksign .and. .notestosigncount>1
                '                      timedmessage("No key set available for " + Trim(userfirst) + Trim(" " + usermiddle) + " " + Trim(userlast) + ".  Notes will not be electronically signed.")
                '                  Else
                '                      timedmessage("No key set available for " + Trim(userfirst) + Trim(" " + usermiddle) + " " + Trim(userlast) + ".  Note will not be electronically signed.")
                '                  End If
                '              End If
            End With
            'endif
        End If
        Me.Close()

    End Sub

    Private Sub TextBox1_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TextBox1.LostFocus
        '        declare integer LogonUser in advapi32.dll string, string, string, long, long, long @lh
        'declare integer CloseHandle in win32api long
        '        If NotMixed Then
        '            logonhandle = 0
        '            winusername = Trim(usernetname)
        '  if at('\',winusername)>0
        '    winusername=subs(winusername,rat('\',winusername)+1)
        '            End If
        '  loginres=LogonUser(winusername+chr(0),.NULL.,trim(thisform.text1.value)+chr(0),3,0,@logonhandle)
        '            If loginres > 0 Then
        '                CloseHandle(logonhandle)
        '    thisform.command2.enabled=.t.
        '            Else
        '    do getconn
        '                    oDom = oConnection.Execute("select SUSER_SNAME()")
        '    if rat('\',oDom.Fields(0).value)>0
        '      mydomain=subs(oDom.Fields(0).value,1,rat('\',oDom.Fields(0).value)-1)
        '                    Else
        '      mydomain= getenv('USERDOMAIN')
        '                    End If
        '    do dropconn
        '                        If "" <> Trim(mydomain) Then
        '                            logonhandle = 0
        '      loginres=LogonUser(winusername+chr(0),mydomain+chr(0),trim(thisform.text1.value)+chr(0),3,0,@logonhandle)
        '                            If loginres > 0 Then
        '                                CloseHandle(logonhandle)
        '        thisform.command2.enabled=.t.
        '                            Else
        '                            End If
        '                        End If
        '  endif
        '        Else
        '        End If

    End Sub

    Private Sub TextBox1_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles TextBox1.TextChanged
        '      If NotMixed Then
        '      Else
        'if upper(trim(this.value))==upper(trim(loginpass))
        '  thisform.command2.enabled=.t.
        '          End If
        '      End If

    End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click
        Me.Close()
    End Sub
End Class