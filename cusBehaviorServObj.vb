Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Imports System.Reflection
Public Class cusBehaviorServObj

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oServObj As cntServObj

    'Data Adapters
    Friend daServObj As New OdbcDataAdapter
    Friend daTimeSlip As New OdbcDataAdapter
    Friend daBillInfo As New OdbcDataAdapter

    'Data Sets
    Friend dsServObj As New DataSet
    Friend dsTimeSlip As New DataSet
    Friend dsBillInfo As New DataSet

    'Connections
    Private ServObjConnection As New OdbcConnection(strconn)
    Private TimeSlipConnection As New OdbcConnection(strconn)
    Private BillInfoConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private ServObjCmd As OdbcCommand
    Private TimeSlipCmd As OdbcCommand
    Private BillInfoCmd As OdbcCommand
    Private ServObjInsertCmd As OdbcCommand
    Private ServObjUpdateCommand As OdbcCommand
    Private ServObjDeleteCommand As OdbcCommand
    Private TimeSlipInsertCommand As OdbcCommand
    Private TimeSlipUpdateCommand As OdbcCommand
    Private TimeSlipDeleteCommand As OdbcCommand

    'ODBC Transactions
    Private ServObjTrans As OdbcTransaction
    Private TimeSlipTrans As OdbcTransaction
    Private BillInfoTrans As OdbcTransaction

    'Transaction Flags
    Private TimeSlipTransCommitted As Boolean
    Private ServObjTransCommitted As Boolean
    Private BillInfoTransCommitted As Boolean

    Friend inedit As Boolean
    Friend WithEvents TabPage3 As System.Windows.Forms.TabPage
    Friend inrevision As Boolean = False
    Friend NotesToSignCount As Integer = 0
    Friend Structure struNotesToSign
        Friend title As String
        Friend notes As String
        Friend type As String
    End Structure
    Friend NotesToSignRay(0) As struNotesToSign '(0, 2)
    Friend HoldNotesRay(0) As struNotesToSign
    Friend FreqRay()
    Friend MonDays()
    Friend sins As Boolean = False
    Friend Page3Edit As Boolean = False
    Friend LoadingForm As Boolean
    Friend UnitTypeRay(0) As String
    Friend FundSrcRay(0) As String
    Friend BillFreqRay(0) As String
    Friend ProgTypeRay(0) As String
    Friend EnrollStatusRay(0) As String
    Friend EnrollProgTypeRay(0) As String
    Friend CountyRay(0) As String
    Friend EnrollProgLocRay(0) As String
    Friend InEditOrInsert As Boolean = False
    Friend InCycleMe As Boolean = False

    Private nCurrentCli As Integer = -9

    Friend Sub ActionOnServObj_Load(ByRef oCtrl As cntServObj, ByRef oForm As PPSDotNet.Form1)

        oServObj = oCtrl
        oMainForm = oForm

        ppsActiveForm = "ServObj"
        LoadingForm = True
        InEditOrInsert = False

        If openclikey <> nCurrentCli Then
            If nCurrentCli = -9 Then
                ' Bind the various container controls 
                ' to procedures of this class
                '------------------------------------
                PerformLogicBindings()

                LoadRays()
                LoadServObjData()
                LoadTimeSlipData() '.dataload()
                If gbImplementBilling Then
                    LoadBillingData()
                End If
                FormatContainer()
            Else
                LoadServObjData()
                LoadTimeSlipData() '.dataload()
                If gbImplementBilling Then
                    LoadBillingData()
                End If
            End If
        Else
            StartServObjTransaction()
            StartTimeSlipTransaction()
            If gbImplementBilling Then
                StartBillInfoTransaction()
            End If
        End If

        oServObj.Visible = True


    End Sub 'ActionOnServObj_Load

    Private Sub FormatContainer()

        With oServObj
            If Not gbImplementBilling Then
                .TabControl1.SelectedTab = .TabPage3
                .TabControl1.TabPages.Remove(.TabControl1.SelectedTab)
                .TabControl1.SelectedTab = .TabPage1
            End If
            TimeSlipTransCommitted = True
            ServObjTransCommitted = True
            BillInfoTransCommitted = True
            .Visible = False

            Dim zed As Integer
            If FromAssess Then
                'assessorform.alwaysontop = False
                'thisform.alwaysontop = True
            End If
            If FromGoals Then
                'goalform.alwaysontop = False
                'thisform.alwaysontop = True
            End If
            If FromRec Then
                'recform.alwaysontop = False
                'thisform.alwaysontop = True
            End If


            If gbImplementBilling Then
                Dim wrkStr(97) As Char
                'thisform.productcodes[z,1]=padr(orays.fields(0).value,50)+" "+padr(orays.fields(1).value,10)+" "+padr(orays.fields(2).value,18)+" "
                '+padr(iif(isnull(orays.fields(3).value),"",orays.fields(3).value),8)+" "+str(orays.fields(4).value,9,2)
                Dim k, r As Integer
                For r = 0 To ProductCodes.GetUpperBound(0)
                    For k = 0 To 97
                        wrkStr(k) = " "
                    Next
                    For k = 0 To ProductCodes(r).ProcDescription.Length - 1
                        wrkStr(k) = ProductCodes(r).ProcDescription.Substring(k, 1)
                    Next
                    For k = 0 To ProductCodes(r).ProcCode.Length - 1
                        wrkStr(k + 51) = ProductCodes(r).ProcCode.Substring(k, 1)
                    Next
                    For k = 0 To ProductCodes(r).ProcProductCode.Length - 1
                        wrkStr(k + 62) = ProductCodes(r).ProcProductCode.Substring(k, 1)
                    Next
                    If Not ProductCodes(r).ProcModifer.Equals(System.DBNull.Value) Then
                        For k = 0 To ProductCodes(r).ProcModifer.Length - 1
                            wrkStr(k + 81) = ProductCodes(r).ProcModifer.Substring(k, 1)
                        Next
                    End If
                    For k = 0 To ProductCodes(r).ProcCharge.ToString.Length - 1
                        wrkStr(k + 89) = ProductCodes(r).ProcCharge.ToString.Substring(k, 1)
                    Next
                    Dim wrkStr2 As String = ""
                    For k = 0 To 97
                        wrkStr2 = wrkStr2 + wrkStr(k)
                    Next
                    'ProductCodeTable.Rows.Add(New Object() {wrkStr2.ToString, ProductCodes(r).ProcCode, ProductCodes(r).ProcProductCode, ProductCodes(r).ProcModifer, ProductCodes(r).ProcCharge, ProductCodes(r).ProcID})
                    .combo4.Items.Add(wrkStr2)
                    .p2Combo4.Items.Add(wrkStr2)
                Next
            End If

            NotesToSignCount = 0
            .Gsel1.DataGrid.DataSource = dsServObj
            .Gsel1.DataGrid.DataMember = "ServObj"

            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "ServObj"

            FormatGsel("ServObj", .GSel1)

            Dim myDataCol0 As New DataGridTextBoxColumn
            ' 0. objno, 
            ' 1. title, 
            ' 2. rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull,
            ' 3. so_state, 
            ' 4. '' as statdate,
            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Obj #"
                    .MappingName = "objno"
                    .Width = 0.07 * oServObj.Gsel1.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Objective Title"
                    .MappingName = "title"
                    .Width = 0.4 * oServObj.Gsel1.DataGrid.Width  '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(2)
                    .HeaderText = "Person"
                    .MappingName = "clifull"
                    .Width = 0.15 * oServObj.Gsel1.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(3)
                    .HeaderText = "State"
                    .MappingName = "so_state"
                    .Width = 0.15 * oServObj.Gsel1.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(4)
                    .HeaderText = "Revision Date"
                    .MappingName = "statdate"
                    .Width = 0.17 * oServObj.Gsel1.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol0)
                oServObj.Gsel1.DataGrid.TableStyles.Add(ts1)
            End With
            .Gsel1.DataGrid.CaptionVisible = False
            .Gsel1.gInsert.Enabled = permitted("Servobj", "Insert")
            .Gsel1.gEdit.Enabled = permitted("Servobj", "Update")
            .Gsel1.gDelete.Enabled = permitted("Servobj", "Delete")
            .Gsel1.gInsert.Visible = True
            .Gsel1.gEdit.Visible = True
            .Gsel1.gDelete.Visible = True
            .Gsel1.gOK.Visible = False
            .Gsel1.gCancel.Visible = False

            'set up datagrids and databindings here
            .soText1.DataBindings.Add("Text", dsServObj, "ServObj.objno") ' 0. objno, 
            .soText2.DataBindings.Add("Text", dsServObj, "ServObj.title") ' 1. title, 
            ' 2. rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull,
            ' 3. so_state, 
            ' 4. '' as statdate,
            .soStart.DataBindings.Add("Value", dsServObj, "ServObj.startdate") ' 5. startdate, 
            .soTarget.DataBindings.Add("Value", dsServObj, "ServObj.target") ' 6. target, 
            .soCompleted.DataBindings.Add("Value", dsServObj, "ServObj.completed") ' 7. completed, 
            .soCoversFrom.DataBindings.Add("Value", dsServObj, "ServObj.mon_begins") ' 8. mon_begins, 
            .soCoversThru.DataBindings.Add("Value", dsServObj, "ServObj.mon_ending") ' 9. mon_ending, 
            .soInstructions.DataBindings.Add("Text", dsServObj, "ServObj.objective") '10. objective, 
            '.soText1.DataBindings.Add("Text", dsServObj, "ServObj.objno") '11. cyclemon, 
            '.soText1.DataBindings.Add("Text", dsServObj, "ServObj.objno") '12. cycleday, 
            .soNotes.DataBindings.Add("Text", dsServObj, "ServObj.notes") '13. notes, 
            '.soText1.DataBindings.Add("Text", dsServObj, "ServObj.objno") '14. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle AS resfull, 
            .soDiscipline.DataBindings.Add("Text", dsServObj, "ServObj.discipline") '15. discipline, 
            '.soText1.DataBindings.Add("Text", dsServObj, "ServObj.objno") '16. ServObj.resp_key, 
            For zed = 0 To allStaff.GetUpperBound(0)
                .soResponsible.Items.Add(allStaff(zed).StaffName)
            Next
            .soReviewCheck.DataBindings.Add("Checked", dsServObj, "ServObj.in_review") '17. in_review, 
            '.soText1.DataBindings.Add("Text", dsServObj, "ServObj.objno") '18. daycomp, 
            .soStatus.DataBindings.Add("Text", dsServObj, "ServObj.status") '19. status, 
            .check2.DataBindings.Add("Checked", dsServObj, "ServObj.usetimeslips") '20. usetimeslips, 
            .check3.DataBindings.Add("Checked", dsServObj, "ServObj.objsignoff") '21. objsignoff, 
            '22. signature,
            '23. signoffdate, 
            '24. completed as wascomp, 
            '25. executed, 
            '26. servobj_key
            Dim formcap As String
            formcap = " for "
            .Text = mkplural(ReferToServ) + formcap + openfirst + " " + openmiddle + " " + openlast
            'this.pageframe1.page1.label14.caption = refertocli
            .soInstructions.ReadOnly = True
            '.soInstructions.BackColor = .soText1..disabledbackcolor
            '.soInstructions.ForeColor = .soText1.disabledforecolor
            .soNotes.ReadOnly = True
            '.soNotes.BackColor = .text1.disabledbackcolor
            '.soNotes.ForeColor = .text1.disabledforecolor
            .tsWrittenBy.Enabled = False
            .tsNoteDate.Enabled = False
            .tsCoversThrough.Enabled = False
            .tsTimeIn.Enabled = False
            .tsTimeOut.Enabled = False
            .tsUnits.Enabled = False
            .tsNotes.Enabled = False
            ' page2 label 8 is the datagrid col 2 title
            '.label8.caption=trim(thisform.pageFRAME1.page1.gsel1.dataray[max(1,thisform.pageFRAME1.page1.gsel1.list.ListIndex),1])+" - "+trim(thisform.pageFRAME1.page1.gsel1.dataray[max(1,thisform.pageFRAME1.page1.gsel1.list.ListIndex),2])
            CycleMe()
            'hc=set("COMPATIBLE")
            'set compatible off
            If FromRec Then
                'recform.alwaysontop=false
                'oServObj.alwaysontop=true
                'If observe Then
                '    thisform.pageframe1.page1.gsel1.list.ListIndex=ascan(thisform.pageframe1.page1.gsel1.dataray,recform.gsel1.dataray[max(1,recform.gsel1.list.listindex),11],1,0,alen(thisform.pageframe1.page1.gsel1.dataray,2),8)
                'Else
                '    thisform.pageframe1.page1.gsel1.binsert.click()
                'End If
            End If
            If FromAssess Then
                'assessorform.alwaysontop=false
                'oServObj.alwaysontop=true
                'If observe Then
                '    thisform.pageframe1.page1.gsel1.list.ListIndex=ascan(thisform.pageframe1.page1.gsel1.dataray,assessorform.pageframe1.page4.gsel1.dataray[max(1,assessorform.pageframe1.page4.gsel1.list.listindex),12],1,0,alen(thisform.pageframe1.page1.gsel1.dataray,2),8)
                'Else
                '    thisform.pageframe1.page1.gsel1.binsert.click()
                'End If
            End If
            If FromGoals Then
                'goalform.alwaysontop=false
                'oServObj.alwaysontop=true
                'If observe Then
                '   thisform.pageframe1.page1.gsel1.list.ListIndex=ascan(thisform.pageframe1.page1.gsel1.dataray,goalform.gsel2.dataray[max(1,goalform.gsel2.list.listindex),5],1,0,alen(thisform.pageframe1.page1.gsel1.dataray,2),8)
                'Else
                '   thisform.pageframe1.page1.gsel1.binsert.click()
                'End If
            End If
            If FromCarePlan Then
                'careplanform.alwaysontop=false
                'oServObj.alwaysontop=true
                'thisform.windowtype = 1
                'thisform.pageframe1.page1.gsel1.list.ListIndex=ascan(thisform.pageframe1.page1.gsel1.dataray,careplanform.linkedinterventions[max(1,careplanform.pageframe1.page5.list2.listindex),36],1,0,alen(thisform.pageframe1.page1.gsel1.dataray,2),8)
            End If
            If .check2.Checked = True Then
                .TabPage2.Enabled = True 'thisform.pageframe1.page2.Enabled=true
            Else
                .TabPage2.Enabled = False 'thisform.pageframe1.page2.Enabled=false
            End If
            'With thisform.pAGEFRAME1.page1
            If "" <> dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(22) Then '.gsel1.dataray[max(1,.gsel1.list.ListIndex),23]
                .Label3.Text = "Signed By"
                .Gsel1.gEdit.Text = "Revise"
                .Gsel1.gDelete.Enabled = UserIsSysAdmin
                'elseif ""=trim(.gsel1.dataray[max(1,.gsel1.list.ListIndex),23]) and  ctod(.gsel1.dataray[max(1,.gsel1.list.listindex),8])>ctod('01/01/1900') and  .gsel1.dataray[max(1,.gsel1.list.listindex),22]
            ElseIf "" = dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(22) _
               And dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(7) > #1/1/1900# _
               And dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(21) Then
                .Label3.Text = "Responsible"
                .Gsel1.gEdit.Text = "Revise"
                .Gsel1.gDelete.Enabled = UserIsSysAdmin
            Else
                .Label3.Text = "Responsible"
                .Gsel1.gEdit.Text = "Edit"
            End If
            'if "Superseded"$.gsel1.dataray[max(1,.gsel1.list.listindex),4] or  "Signed"$.gsel1.dataray[max(1,.gsel1.list.listindex),4]
            If dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(3).trim.indexof("Superseded") > -1 _
            Or dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(3).trim.indexof("Signed") > -1 Then
                .Gsel1.gDelete.Enabled = UserIsSysAdmin
                .Gsel2.gDelete.Enabled = False
            Else
                .Gsel1.gDelete.Enabled = True
            End If
            If dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(3).trim.indexof("Superseded") > -1 Then '"Superseded"$.gsel1.dataray[max(1,.gsel1.list.listindex),4]
                .Gsel2.gInsert.Enabled = False
            End If
            'this.refreshthis()

            'if thisform.pageframe1.page1.gsel1.dataray[1,17]>0
            If dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(16) > 0 Then
                Dim skeyat As Integer
                skeyat = 0
                For skeyat = 0 To allStaff.GetUpperBound(0)
                    If allStaff(skeyat).StaffKey = dsServObj.Tables(0).Rows(Math.Max(0, .Gsel1.DataGrid.CurrentRowIndex))(16) Then
                        .soResponsible.SelectedIndex = skeyat
                        Exit For
                    End If
                Next
                'skeyat=ascan(allstaff,thisform.pageframe1.page1.gsel1.dataray[1,17])
            Else
                'thisform.pageframe1.page1.combo1.listindex = 0
                .soResponsible.SelectedIndex = -1
            End If

            'set compatible &hc
            'With thisform.pageframe1.page2.gsel1
            '.foreignkeyvalue[1]=thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,27]

            Dim ts2 As New DataGridTableStyle
            ts2.MappingName = "TimeSlip"

            FormatGsel("TimeSlip", .GSel2)

            Dim myDataCol1 As New DataGridTextBoxColumn
            ' 0. actiondate,
            ' 1. ts_status, 
            With ts2.GridColumnStyles
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Time Slip Date"
                    .MappingName = "actiondate"
                    .Width = 0.49 * oServObj.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Time Slip State"
                    .MappingName = "ts_status"
                    .Width = 0.49 * oServObj.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(myDataCol1)
                oServObj.Gsel2.DataGrid.TableStyles.Add(ts2)
            End With
            .Gsel2.DataGrid.CaptionVisible = True
            .Gsel2.DataGrid.CaptionText = dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(0).trim + " - " + dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(1).trim
            .GSel2.gInsert.Enabled = permitted("Todolisttimeslip", "Insert")
            .Gsel2.gEdit.Enabled = permitted("Todolisttimeslip", "Update")
            .Gsel2.gDelete.Enabled = permitted("Todolisttimeslip", "Delete")
            .GSel2.gInsert.Visible = True
            .Gsel2.gEdit.Visible = True
            .Gsel2.gDelete.Visible = True
            .Gsel2.gOK.Visible = False
            .Gsel2.gCancel.Visible = False

            .tsNoteDate.DataBindings.Add("Value", dsTimeSlip, "TimeSlip.actiondate") ' 0. actiondate
            ' 1. ts_status, 
            .tsTimeIn.DataBindings.Add("Value", dsTimeSlip, "TimeSlip.t_timein") ' 2. timein,
            .tsTimeOut.DataBindings.Add("Value", dsTimeSlip, "TimeSlip.t_timeout") ' 3. timeout 
            .tsUnits.DataBindings.Add("Value", dsTimeSlip, "TimeSlip.units") ' 4. units,
            .tsNotes.DataBindings.Add("Text", dsTimeSlip, "TimeSlip.notes") ' 5. notes,
            ' 6. signature, 
            .tsCoversThrough.DataBindings.Add("Value", dsTimeSlip, "TimeSlip.coversthru") ' 7. coversthru,
            ' 8. signoffdate, 
            ' 9. servobj_key, 
            '.HTextBox6.DataBindings.Add("Text", dsTimeSlip, "Timeslip.writer") '10. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as writer,
            For zed = 0 To allStaff.GetUpperBound(0)
                .tsWrittenBy.Items.Add(allStaff(zed).StaffName)
            Next
            .p2Check1.DataBindings.Add("Checked", dsTimeSlip, "TimeSlip.date_range") '. date_range, 
            .DateTimePicker5.DataBindings.Add("Value", dsTimeSlip, "TimeSlip.revisiondate") '13. revisiondate,
            .p2Text7.DataBindings.Add("Text", dsTimeSlip, "TimeSlip.bilprocedu") '14. bilprocedu,
            .HTextBox6.DataBindings.Add("Text", dsTimeSlip, "TimeSlip.bilproduct") '15. bilproduct 
            .p2Text6.DataBindings.Add("Text", dsTimeSlip, "TimeSlip.bilunitcost") '16. bilunitcost,
            '17. bilunitmsur, 
            For zed = 0 To UnitTypeRay.GetUpperBound(0)
                .p2Combo1.Items.Add(UnitTypeRay(zed))
            Next
            '18. bilprovr_key, 
            '19. bilcomments, 
            '20. enroll_key, 
            .DateTimePicker6.DataBindings.Add("Value", dsTimeSlip, "TimeSlip.bilexpdate") '21. bilexpdate, 
            .p2Modi2.DataBindings.Add("Text", dsTimeSlip, "TimeSlip.bilprocmodi") '22. bilprocmodi, 
            '23. bilprockey, 
            '12. timeslip_key 

            If .Gsel1.DataGrid.CurrentRowIndex > -1 Then '.gsel1.list.listindex > 0 Then
                If dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(3).indexof("Superseded") > -1 Then '"Superseded"$.gsel1.dataray[max(1,.gsel1.list.listindex),4] 
                    .Gsel1.gEdit.Enabled = False
                End If
            Else
                .Gsel1.gEdit.Enabled = False
                .Gsel1.gInsert.Enabled = True
                .Gsel1.gDelete.Enabled = False
            End If
            'With thisform.pageframe1.page2
            If dsTimeSlip.Tables(0).Rows.Count > 0 Then '.gsel1.rowcount > 0 Then
                .Gsel2.DataGrid.CurrentRowIndex = 0 '.gsel1.list.listindex = 1
                'if "Signed"$.gsel1.dataray[.gsel1.list.listindex,2]
                If dsTimeSlip.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(1).indexof("Signed") > -1 Then
                    .p2Label5.Text = "Signed By"
                    .Gsel2.gEdit.Text = "Revise"
                    .Gsel2.gDelete.Enabled = UserIsSysAdmin
                Else
                    'if "Revi"$.gsel1.dataray[.gsel1.list.listindex,2]
                    If dsTimeSlip.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(1).indexof("Revi") > -1 Then
                        .p2Label5.Text = "Revised By"
                        .Gsel2.gEdit.Text = "Edit"
                        .Gsel2.gDelete.Enabled = True
                    Else
                        .p2Label5.Text = "Written By"
                        .Gsel2.gEdit.Text = "Edit"
                        .Gsel2.gDelete.Enabled = True
                    End If
                End If
                'if "Revi"$.gsel1.dataray[.gsel1.list.listindex,2]
                If dsTimeSlip.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(1).indexof("Revi") > -1 Then
                    .p2Label6.Text = "Revised Date"
                Else
                    .p2Label6.Text = "Note Date"
                End If
            Else
                .Gsel2.gEdit.Enabled = False
                .Gsel2.gInsert.Enabled = True
                .Gsel2.gDelete.Enabled = False
            End If
            If sins Then
                Dim e As System.EventArgs
                ActionOn_Gsel1_Insert_Click(Me, e) 'thisform.pageframe1.page1.gsel1.binsert.click()
                'If fromassess Then
                '    thisform.pageframe1.page1.text2.value = assessorform.pageframe1.page4.gsel1.textbox1.value
                'ElseIf fromgoals Then
                '    thisform.pageframe1.page1.text2.value = goalform.gsel2.textbox1.value
                'End If
            End If
            'If glcustomWRC Then
            '    .Label5.Text = "Notes" + .Label5.Text 'thisform.pageframe1.page1.label19.Visible = True
            'End If


            If gbImplementBilling Then
                '.p2Label14.Visible = True
                '.p2Label13.Visible = True
                '.p2Text6.Visible = True
                ' 0. 0 as wtfc, 
                ' 1. code1, 
                ' 2. code2, 
                ' 3. code3, 
                ' ''.progtype_Combo.DataBindings.Add("Text", dsBillInfo, "BillInfo.progloc") ' 4. progloc, 
                For zed = 0 To EnrollProgTypeRay.GetUpperBound(0)
                    .progtype_Combo.Items.Add(EnrollProgTypeRay(zed))
                Next
                ' ''.progloc_combo.DataBindings.Add("Text", dsBillInfo, "BillInfo.progtype") ' 5. progtype, 
                For zed = 0 To EnrollProgLocRay.GetUpperBound(0)
                    .progloc_combo.Items.Add(EnrollProgLocRay(zed))
                Next
                ' 6. prov_key, 
                ' ''.provider_combo.DataBindings.Add("Text", dsBillInfo, "BillInfo.provider") ' 7. provider, 
                For zed = 0 To AllProviders.GetUpperBound(0)
                    .provider_combo.Items.Add(AllProviders(zed).ProvNo.Trim + " " + AllProviders(zed).ProvName.Trim)
                Next
                ' 8. reascomp, 
                '*********** 9. resp_key, 
                ' ''.ru_combo.DataBindings.Add("Text", dsBillInfo, "BillInfo.ru") '10. ru, 
                For zed = 0 To CountyRay.GetUpperBound(0)
                    .ru_combo.Items.Add(CountyRay(zed))
                Next
                .DateTimePicker1.DataBindings.Add("Value", dsBillInfo, "BillInfo.start") '11. start, 
                .DateTimePicker2.DataBindings.Add("Value", dsBillInfo, "BillInfo.endd") '12. endd, 
                ' ''.status_Combo.DataBindings.Add("Text", dsBillInfo, "BillInfo.status") '13. status, 
                For zed = 0 To EnrollStatusRay.GetUpperBound(0)
                    .status_Combo.Items.Add(EnrollStatusRay(zed))
                Next
                .title_Text.DataBindings.Add("Text", dsBillInfo, "BillInfo.title") '14. title, 
                .Text1.DataBindings.Add("Text", dsBillInfo, "BillInfo.bilprocedu") '15. bilprocedu, 
                .Text2.DataBindings.Add("Text", dsBillInfo, "BillInfo.bilproduct") '16. bilproduct, 
                .p3Check2.DataBindings.Add("Checked", dsBillInfo, "BillInfo.bilapproved") '17. bilapproved, 
                .Text12.DataBindings.Add("Text", dsBillInfo, "BillInfo.bildollaralloc") '18. bildollaralloc, 
                .Text4.DataBindings.Add("Text", dsBillInfo, "BillInfo.bildollarapprvd") '19. bildollarapprvd, 
                .Text5.DataBindings.Add("Text", dsBillInfo, "BillInfo.bilunitcost") '20. bilunitcost, 
                '21. bilfreq, 
                For zed = 0 To BillFreqRay.GetUpperBound(0)
                    .p3Combo3.Items.Add(BillFreqRay(zed))
                Next
                '22. bilunitmsur, 
                For zed = 0 To UnitTypeRay.GetUpperBound(0)
                    .p3Combo1.Items.Add(UnitTypeRay(zed))
                Next
                '.p3Combo2.DataBindings.Add("Text", dsBillInfo, "BillInfo.bilfundsrc") '23. bilfundsrc, 
                For zed = 0 To FundSrcRay.GetUpperBound(0)
                    .p3Combo2.Items.Add(FundSrcRay(zed))
                Next
                .HTextBox1.DataBindings.Add("Text", dsBillInfo, "BillInfo.notes") '24. notes, 
                .Modi1.DataBindings.Add("Text", dsBillInfo, "BillInfo.bilprocmodi") '25. bilprocmodi, 
                .subtitle_Text.DataBindings.Add("Text", dsBillInfo, "BillInfo.subtitle") '26. subtitle, 
                '27. bilprockey, 
                '28. groupat_key, 
                ShowTSbillingFields()
                biEnabler(False)
            Else
                .p2Label14.Visible = False
                .p2Label13.Visible = False
                .p2Text6.Visible = False
                .p2Check2.Visible = False
                .p2Label17.Visible = False
                .p2Combo4.Visible = False
                .Modi_Label.Visible = False
                .DateTimePicker6.Visible = False
                .p2Check3.Visible = False
                .p2Label15.Visible = False
                .p2Modi2.Visible = False
                .p2Label16.Visible = False
                .p2Text7.Visible = False
                .p2Label11.Visible = False
                .HTextBox6.Visible = False
            End If



            soEnabler(False)
            tsEnabler(False)
            .Visible = True
            LoadingForm = False


            soEnabler(False)
            tsEnabler(False)

            .Visible = True
        End With
    End Sub
    Private Sub StartServObjTransaction()
        GetServObjConnection()
        ServObjTrans = ServObjConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        ServObjCmd.Transaction = ServObjTrans
        ServObjTransCommitted = False
    End Sub
    Private Sub LoadServObjData()

        If ServObjTransCommitted Then
            StartServObjTransaction()
        End If

        Dim tq As String = ""
        ' 0. objno, 
        ' 1. title, 
        ' 2. rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull,
        ' 3. so_state, 
        ' 4. '' as statdate,
        ' 5. startdate, 
        ' 6. target, 
        ' 7. completed, 
        ' 8. mon_begins, 
        ' 9. mon_ending, 
        '10. objective, 
        '11. cyclemon, 
        '12. cycleday, 
        '13. notes, 
        '14. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle AS resfull, 
        '15. discipline, 
        '16. ServObj.resp_key, 
        '17. in_review, 
        '18. daycomp, 
        '19. status, 
        '20. usetimeslips, 
        '21. objsignoff, 
        '22. signature,
        '23. signoffdate, 
        '24. completed as wascomp, 
        '25. executed, 
        '26. servobj_key

        'If usersorevhist Then
        '    tq = "Select objno, title, rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull,so_state, '' as statdate,"
        '    tq = tq + "case when startdate='01/01/1900' then '' else convert(char(10),startdate,101) end as startdate, "
        '    tq = tq + "case when target='01/01/1900' then '' else convert(char(10),target,101) end as target, "
        '    tq = tq + "case when completed='01/01/1900' then '' else convert(char(10),completed,101) end as completed, "
        '    tq = tq + "case when mon_begins='01/01/1900' then '' else convert(char(10),mon_begins,101) end as mon_begins, "
        '    tq = tq + "case when mon_ending='01/01/1900' then '' else convert(char(10),mon_ending,101) end as mon_ending, "
        '    tq = tq + "objective, cyclemon, cycleday, notes, "
        '    tq = tq + "rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle AS resfull, discipline,servobj.resp_key, in_review,daycomp, status,usetimeslips,objsignoff,signature, "
        '    tq = tq + "case when signoffdate='01/01/1900' then '' else convert(char(10),signoffdate,101) end as signoffdate, "
        '    tq = tq + "case when completed='01/01/1900' then '' else convert(char(10),completed,101) end as wascomp, executed, servobj_key from servobj "
        '    tq = tq + "left outer join staff on servobj.resp_key=staff.staff_key left outer join clients on servobj.client_key=clients.client_key where plan_key=0 and servobj.client_key =" + Trim(Str(openclikey)) + " order by objno, executed desc,"
        '    tq = tq + "case when rtrim(so_state)='' then 1 when so_state='Original' then 2 when so_state='Original - Superseded' then 3 when so_state='Original - Completed' then 4 when so_state='Original - Signed' then 5 when so_state='Revision' then "
        '    tq = tq + "6 when so_state='Revision - Superseded' then 7 when so_state='Revision - Completed' then 8 when so_state='Revision - Signed' then 9 else 10 end"
        'Else
        '    tq = "Select objno, title, rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull,so_state, '' as statdate,"
        '    tq = tq + "case when startdate='01/01/1900' then '' else convert(char(10),startdate,101) end as startdate, "
        '    tq = tq + "case when target='01/01/1900' then '' else convert(char(10),target,101) end as target, "
        '    tq = tq + "case when completed='01/01/1900' then '' else convert(char(10),completed,101) end as completed, "
        '    tq = tq + "case when mon_begins='01/01/1900' then '' else convert(char(10),mon_begins,101) end as mon_begins, "
        '    tq = tq + "case when mon_ending='01/01/1900' then '' else convert(char(10),mon_ending,101) end as mon_ending, "
        '    tq = tq + "objective, cyclemon, cycleday, notes, "
        '    tq = tq + "rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle AS resfull, discipline,servobj.resp_key, in_review,daycomp, status,usetimeslips,objsignoff,signature, "
        '    tq = tq + "case when signoffdate='01/01/1900' then '' else convert(char(10),signoffdate,101) end as signoffdate, "
        '    tq = tq + "case when completed='01/01/1900' then '' else convert(char(10),completed,101) end as wascomp, executed, servobj_key from servobj "
        '    tq = tq + "left outer join staff on servobj.resp_key=staff.staff_key left outer join clients on servobj.client_key=clients.client_key "
        '    tq = tq + "where plan_key=0 and servobj.client_key =" + Trim(Str(openclikey)) + " and servobj.so_state not like '%Superseded' order by objno, executed desc,"
        '    tq = tq + "case when rtrim(so_state)='' then 1 when so_state='Original' then 2 when so_state='Original - Superseded' then 3 when so_state='Original - Completed' then 4 when so_state='Original - Signed' then 5 when so_state='Revision' then "
        '    tq = tq + "6 when so_state='Revision - Superseded' then 7 when so_state='Revision - Completed' then 8 when so_state='Revision - Signed' then 9 else 10 end"
        'End If
        If usersorevhist Then
            tq = "Select objno, title, rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull,so_state, '' as statdate,"
            tq = tq + "startdate, target, completed, mon_begins, mon_ending, objective, cyclemon, cycleday, notes, "
            tq = tq + "rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle AS resfull, discipline,servobj.resp_key, in_review,daycomp, status,usetimeslips,objsignoff,signature, "
            tq = tq + "signoffdate, completed as wascomp, executed, servobj_key from servobj "
            tq = tq + "left outer join staff on servobj.resp_key=staff.staff_key left outer join clients on servobj.client_key=clients.client_key where plan_key=0 and servobj.client_key =" + Trim(Str(openclikey)) + " order by objno, executed desc,"
            tq = tq + "case when rtrim(so_state)='' then 1 when so_state='Original' then 2 when so_state='Original - Superseded' then 3 when so_state='Original - Completed' then 4 when so_state='Original - Signed' then 5 when so_state='Revision' then "
            tq = tq + "6 when so_state='Revision - Superseded' then 7 when so_state='Revision - Completed' then 8 when so_state='Revision - Signed' then 9 else 10 end"
        Else
            tq = "Select objno, title, rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull,so_state, '' as statdate,"
            tq = tq + "startdate, target, completed, mon_begins, mon_ending, objective, cyclemon, cycleday, notes, "
            tq = tq + "rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle AS resfull, discipline,servobj.resp_key, in_review,daycomp, status,usetimeslips,objsignoff,signature, "
            tq = tq + "signoffdate, completed as wascomp, executed, servobj_key from servobj "
            tq = tq + "left outer join staff on servobj.resp_key=staff.staff_key left outer join clients on servobj.client_key=clients.client_key "
            tq = tq + "where plan_key=0 and servobj.client_key =" + Trim(Str(openclikey)) + " and servobj.so_state not like '%Superseded' order by objno, executed desc,"
            tq = tq + "case when rtrim(so_state)='' then 1 when so_state='Original' then 2 when so_state='Original - Superseded' then 3 when so_state='Original - Completed' then 4 when so_state='Original - Signed' then 5 when so_state='Revision' then "
            tq = tq + "6 when so_state='Revision - Superseded' then 7 when so_state='Revision - Completed' then 8 when so_state='Revision - Signed' then 9 else 10 end"
        End If
        'dimension this.dontpostcol[1,this.postcols]
        'this.dontpostcol[3]=true
        'this.dontpostcol[5]=true
        'this.dontpostcol[15]=true
        'this.dontpostcol[25]=true
        Try
            ServObjCmd.CommandText = tq
            daServObj.SelectCommand = ServObjCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daServObj)
            daServObj.Fill(dsServObj, "ServObj")
            daServObj.InsertCommand = cb.GetInsertCommand()
            Try
                daServObj.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "UPDATE SERVOBJ SET OBJNO=?, TITLE=?, SO_STATE=?, STARTDATE=?,  TARGET=?, COMPLETED=?, MON_BEGINS=?, "
                tq = tq + "MON_ENDING=?, OBJECTIVE=?, CYCLEMON=?, CYCLEDAY=?, NOTES=?, DISCIPLINE=?, RESP_KEY=?, IN_REVIEW=?, "
                tq = tq + "DAYCOMP=?, STATUS=?, USETIMESLIPS=?, OBJSIGNOFF=?, SIGNATURE=?, SIGNOFFDATE=?, EXECUTED=? WHERE SERVOBJ_KEY=?"

                daServObj.UpdateCommand = New OdbcCommand(tq, ServObjConnection)
                ' 0. OBJNO, 
                daServObj.UpdateCommand.Parameters.Add("@OBJNO", OdbcType.Char)
                daServObj.UpdateCommand.Parameters(0).SourceColumn = "OBJNO"
                ' 1. TITLE, 
                daServObj.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                daServObj.UpdateCommand.Parameters(1).SourceColumn = "TITLE"
                ' 3. SO_STATE, 
                daServObj.UpdateCommand.Parameters.Add("@SO_STATE", OdbcType.Char)
                daServObj.UpdateCommand.Parameters(2).SourceColumn = "SO_STATE"
                ' 5. STARTDATE, 
                daServObj.UpdateCommand.Parameters.Add("@STARTDATE", OdbcType.DateTime)
                daServObj.UpdateCommand.Parameters(3).SourceColumn = "STARTDATE"
                ' 6. TARGET, 
                daServObj.UpdateCommand.Parameters.Add("@TARGET", OdbcType.DateTime)
                daServObj.UpdateCommand.Parameters(4).SourceColumn = "TARGET"
                ' 7. COMPLETED, 
                daServObj.UpdateCommand.Parameters.Add("@COMPLETED", OdbcType.DateTime)
                daServObj.UpdateCommand.Parameters(5).SourceColumn = "COMPLETED"
                ' 8. MON_BEGINS, 
                daServObj.UpdateCommand.Parameters.Add("@MON_BEGINS", OdbcType.DateTime)
                daServObj.UpdateCommand.Parameters(6).SourceColumn = "MON_BEGINS"
                ' 9. MON_ENDING, 
                daServObj.UpdateCommand.Parameters.Add("@MON_ENDING", OdbcType.DateTime)
                daServObj.UpdateCommand.Parameters(7).SourceColumn = "MON_ENDING"
                '10. OBJECTIVE, 
                daServObj.UpdateCommand.Parameters.Add("@OBJECTIVE", OdbcType.Text)
                daServObj.UpdateCommand.Parameters(8).SourceColumn = "OBJECTIVE"
                '11. CYCLEMON, 
                daServObj.UpdateCommand.Parameters.Add("@CYCLEMON", OdbcType.SmallInt)
                daServObj.UpdateCommand.Parameters(9).SourceColumn = "CYCLEMON"
                '12. CYCLEDAY, 
                daServObj.UpdateCommand.Parameters.Add("@CYCLEDAY", OdbcType.SmallInt)
                daServObj.UpdateCommand.Parameters(10).SourceColumn = "CYCLEDAY"
                '13. NOTES, 
                daServObj.UpdateCommand.Parameters.Add("@NOTES", OdbcType.Text)
                daServObj.UpdateCommand.Parameters(11).SourceColumn = "NOTES"
                '15. DISCIPLINE, 
                daServObj.UpdateCommand.Parameters.Add("@DISCIPLINE", OdbcType.Char)
                daServObj.UpdateCommand.Parameters(12).SourceColumn = "DISCIPLINE"
                '16. RESP_KEY, 
                daServObj.UpdateCommand.Parameters.Add("@RESP_KEY", OdbcType.Int)
                daServObj.UpdateCommand.Parameters(13).SourceColumn = "RESP_KEY"
                '17. IN_REVIEW, 
                daServObj.UpdateCommand.Parameters.Add("@IN_REVIEW", OdbcType.Bit)
                daServObj.UpdateCommand.Parameters(14).SourceColumn = "IN_REVIEW"
                '18. DAYCOMP, 
                daServObj.UpdateCommand.Parameters.Add("@DAYCOMP", OdbcType.SmallInt)
                daServObj.UpdateCommand.Parameters(15).SourceColumn = "DAYCOMP"
                '19. STATUS, 
                daServObj.UpdateCommand.Parameters.Add("@STATUS", OdbcType.Char)
                daServObj.UpdateCommand.Parameters(16).SourceColumn = "STATUS"
                '20. USETIMESLIPS, 
                daServObj.UpdateCommand.Parameters.Add("@USETIMESLIPS", OdbcType.Bit)
                daServObj.UpdateCommand.Parameters(17).SourceColumn = "USETIMESLIPS"
                '21. OBJSIGNOFF, 
                daServObj.UpdateCommand.Parameters.Add("@OBJSIGNOFF", OdbcType.Bit)
                daServObj.UpdateCommand.Parameters(18).SourceColumn = "OBJSIGNOFF"
                '22. SIGNATURE,
                daServObj.UpdateCommand.Parameters.Add("@SIGNATURE", OdbcType.Text)
                daServObj.UpdateCommand.Parameters(19).SourceColumn = "SIGNATURE"
                '23. SIGNOFFDATE, 
                daServObj.UpdateCommand.Parameters.Add("@SIGNOFFDATE", OdbcType.DateTime)
                daServObj.UpdateCommand.Parameters(20).SourceColumn = "SIGNOFFDATE"
                '25. EXECUTED, 
                daServObj.UpdateCommand.Parameters.Add("@EXECUTED", OdbcType.DateTime)
                daServObj.UpdateCommand.Parameters(21).SourceColumn = "EXECUTED"
                '26. SERVOBJ_KEY
                daServObj.UpdateCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                daServObj.UpdateCommand.Parameters(22).SourceColumn = "SERVOBJ_KEY"
                daServObj.UpdateCommand.Transaction = daServObj.InsertCommand.Transaction

            End Try
            Try
                daServObj.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daServObj.DeleteCommand = New OdbcCommand("DELETE SERVOBJ WHERE SERVOBJ_KEY = ?", ServObjConnection)
                daServObj.DeleteCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                daServObj.DeleteCommand.Parameters(0).Value = "SERVOBJ_KEY"
                daServObj.DeleteCommand.Transaction = daServObj.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access ServObj table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ServObj")
        End Try

        '*!*  In order to handle existing service objectives which may not yet have the so_state populated, loop through the dataray and determine the proper
        '*!*  values.  There will be no revised service objectives without the so_state populated, nor will there be any signed objectives without the so_state
        '*!*  populated.  Therefor we can assume that all unpopulated objectives are wither "Original" or "Original - Completed"
        'With thisform.pageframe1.page1.gsel1
        Dim mojo As Integer
        For mojo = 0 To dsServObj.Tables(0).Rows.Count - 1
            dsServObj.Tables(0).Rows(mojo)(4) = IIf(dsServObj.Tables(0).Rows(mojo)(25) = #1/1/1900#, "", dsServObj.Tables(0).Rows(mojo)(25).ToString.Trim) '.dataray[mojo,5]=iif(dtoc(.dataray[mojo,26])="01/01/1900","",ttoc(.dataray[mojo,26]))
            If "" = dsServObj.Tables(0).Rows(mojo)(3).trim Then 'trim(.dataray[mojo,4])
                If "" = dsServObj.Tables(0).Rows(mojo)(7).ToString.Trim Then 'trim(.dataray[mojo,8])
                    dsServObj.Tables(0).Rows(mojo)(3) = "Original" '.dataray[mojo,4]="Original"
                ElseIf dsServObj.Tables(0).Rows(mojo)(7) > #1/1/1900# Then 'ctod(.dataray[mojo,8])>ctod('01/01/1900')
                    dsServObj.Tables(0).Rows(mojo)(3) = "Original - Completed" '.dataray[mojo,4]="Original - Completed"
                Else
                    dsServObj.Tables(0).Rows(mojo)(3) = "Original" '.dataray[mojo,4]="Original"
                End If
            End If
        Next
        'thisform.pageframe1.page1.text1.maxlength=this.fiellength[1]
        'thisform.pageframe1.page1.text2.maxlength=this.fiellength[2]

    End Sub 'LoadServObjData
    Private Sub StartTimeSlipTransaction()
        GetTimeSlipConnection()
        TimeSlipTrans = TimeSlipConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        TimeSlipCmd.Transaction = TimeSlipTrans
        TimeSlipTransCommitted = False
    End Sub
    Private Sub LoadTimeSlipData()
        If TimeSlipTransCommitted Then
            StartTimeSlipTransaction()
        End If
        ' 0. actiondate,
        ' 1. ts_status, 
        ' 2. timein, 
        ' 3. timeout, 
        ' 4. units, 
        ' 5. notes, 
        ' 6. signature, 
        ' 7. coversthru, 
        ' 8. signoffdate, 
        ' 9. servobj_key, 
        '10. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as writer,
        '11. resp_key, 
        '12. date_range, 
        '13. revisiondate, 
        '14. bilprocedu, 
        '15. bilproduct, 
        '16. bilunitcost, 
        '17. bilunitmsur, 
        '18. bilprovr_key, 
        '19. bilcomments, 
        '20. enroll_key, 
        '21. bilexpdate, 
        '22. bilprocmodi, 
        '23. bilprockey, 
        '24. timeslip_key()
        Dim tq As String = ""
        tq = "Select actiondate,ts_status, t_timein, t_timeout, units, notes, signature, coversthru, signoffdate, servobj_key, rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle "
        tq = tq + "as writer,resp_key,date_range,revisiondate, "
        tq = tq + "bilprocedu, bilproduct, bilunitcost, bilunitmsur, bilprovr_key, bilcomments, enroll_key, bilexpdate, bilprocmodi, bilprockey, timeslip_key from todolisttimeslip left outer join staff on staff_key=resp_key where servobj_key="
        tq = tq + dsServObj.Tables(0).Rows(oServObj.GSel1.DataGrid.CurrentRowIndex)(26).ToString.Trim 'str(thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.ListIndex,27])
        tq = tq + " order by coversthru desc"
        'this.dontpostcol[10]=true
        'this.dontpostcol[11]=true
        Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daTimeSlip)
        Try
            TimeSlipCmd.CommandText = tq
            daTimeSlip.SelectCommand = TimeSlipCmd
            daTimeSlip.Fill(dsTimeSlip, "TimeSlip")
            daTimeSlip.InsertCommand = cb.GetInsertCommand()
            Try
                daTimeSlip.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "UPDATE TODOLISTTIMESLIP SET ACTIONDATE=?,TS_STATUS=?, T_TIMEIN=?, T_TIMEOUT=?, UNITS=?, NOTES=?, "
                tq = tq + "SIGNATURE=?, COVERSTHRU=?, SIGNOFFDATE=?, SERVOBJ_KEY=?, RESP_KEY=? WHERE TIMESLIP_KEY=? "
                daTimeSlip.UpdateCommand = New OdbcCommand(tq, TimeSlipConnection)
                ' 0. ACTIONDATE,
                daTimeSlip.UpdateCommand.Parameters.Add("@ACTIONDATE", OdbcType.DateTime)
                daTimeSlip.UpdateCommand.Parameters(0).SourceColumn = "ACTIONDATE"
                ' 1. TS_STATUS, 
                daTimeSlip.UpdateCommand.Parameters.Add("@TS_STATUS", OdbcType.Char)
                daTimeSlip.UpdateCommand.Parameters(1).SourceColumn = "TS_STATUS"
                ' 2. T_TIMEIN, 
                daTimeSlip.UpdateCommand.Parameters.Add("@T_TIMEIN", OdbcType.SmallDateTime)
                daTimeSlip.UpdateCommand.Parameters(2).SourceColumn = "T_TIMEIN"
                ' 3. T_TIMEOUT, 
                daTimeSlip.UpdateCommand.Parameters.Add("@T_TIMEOUT", OdbcType.SmallDateTime)
                daTimeSlip.UpdateCommand.Parameters(3).SourceColumn = "T_TIMEOUT"
                ' 4. UNITS, 
                daTimeSlip.UpdateCommand.Parameters.Add("@UNITS", OdbcType.Int)
                daTimeSlip.UpdateCommand.Parameters(4).SourceColumn = "UNITS"
                ' 5. NOTES, 
                daTimeSlip.UpdateCommand.Parameters.Add("@NOTES", OdbcType.Text)
                daTimeSlip.UpdateCommand.Parameters(5).SourceColumn = "NOTES"
                ' 6. SIGNATURE, 
                daTimeSlip.UpdateCommand.Parameters.Add("@SIGNATURE", OdbcType.Text)
                daTimeSlip.UpdateCommand.Parameters(6).SourceColumn = "SIGNATURE"
                ' 7. COVERSTHRU, 
                daTimeSlip.UpdateCommand.Parameters.Add("@COVERSTHRU", OdbcType.DateTime)
                daTimeSlip.UpdateCommand.Parameters(7).SourceColumn = "COVERSTHRU"
                ' 8. SIGNOFFDATE, 
                daTimeSlip.UpdateCommand.Parameters.Add("@SIGNOFFDATE", OdbcType.DateTime)
                daTimeSlip.UpdateCommand.Parameters(8).SourceColumn = "SIGNOFFDATE"
                ' 9. SERVOBJ_KEY, 
                daTimeSlip.UpdateCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                daTimeSlip.UpdateCommand.Parameters(9).SourceColumn = "SERVOBJ_KEY"
                '11. RESP_KEY, 
                daTimeSlip.UpdateCommand.Parameters.Add("@RESP_KEY", OdbcType.Int)
                daTimeSlip.UpdateCommand.Parameters(10).SourceColumn = "RESP_KEY"
                '12. DATE_RANGE, 
                daTimeSlip.UpdateCommand.Parameters.Add("@DATE_RANGE", OdbcType.Bit)
                daTimeSlip.UpdateCommand.Parameters(11).SourceColumn = "DATE_RANGE"
                '13. REVISIONDATE, 
                daTimeSlip.UpdateCommand.Parameters.Add("@REVISIONDATE", OdbcType.DateTime)
                daTimeSlip.UpdateCommand.Parameters(12).SourceColumn = "REVISIONDATE"
                '14. BILPROCEDU, 
                daTimeSlip.UpdateCommand.Parameters.Add("@BILPROCEDU", OdbcType.Char)
                daTimeSlip.UpdateCommand.Parameters(13).SourceColumn = "BILPROCEDU"
                '15. BILPRODUCT, 
                daTimeSlip.UpdateCommand.Parameters.Add("@BILPRODUCT", OdbcType.Char)
                daTimeSlip.UpdateCommand.Parameters(14).SourceColumn = "BILPRODUCT"
                '16. BILUNITCOST, 
                daTimeSlip.UpdateCommand.Parameters.Add("@BILUNITCOST", OdbcType.Int)
                daTimeSlip.UpdateCommand.Parameters(15).SourceColumn = "BILUNITCOST"
                '17. BILUNITMSUR, 
                daTimeSlip.UpdateCommand.Parameters.Add("@BILUNITMSUR", OdbcType.Char)
                daTimeSlip.UpdateCommand.Parameters(16).SourceColumn = "BILUNITMSUR"
                '18. BILPROVR_KEY, 
                daTimeSlip.UpdateCommand.Parameters.Add("@BILPROVR_KEY", OdbcType.Int)
                daTimeSlip.UpdateCommand.Parameters(17).SourceColumn = "BILPROVR_KEY"
                '19. BILCOMMENTS, 
                daTimeSlip.UpdateCommand.Parameters.Add("@BILCOMMENTS", OdbcType.Char)
                daTimeSlip.UpdateCommand.Parameters(18).SourceColumn = "BILCOMMENTS"
                '20. ENROLL_KEY, 
                daTimeSlip.UpdateCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                daTimeSlip.UpdateCommand.Parameters(19).SourceColumn = "ENROLL_KEY"
                '21. BILEXPDATE, 
                daTimeSlip.UpdateCommand.Parameters.Add("@BILEXPDATE", OdbcType.DateTime)
                daTimeSlip.UpdateCommand.Parameters(20).SourceColumn = "BILEXPDATE"
                '22. BILPROCMODI, 
                daTimeSlip.UpdateCommand.Parameters.Add("@BILPROCMODI", OdbcType.Char)
                daTimeSlip.UpdateCommand.Parameters(21).SourceColumn = "BILPROCMODI"
                '23. BILPROCKEY, 
                daTimeSlip.UpdateCommand.Parameters.Add("@BILPROCKEY", OdbcType.Int)
                daTimeSlip.UpdateCommand.Parameters(22).SourceColumn = "BILPROCKEY"
                '24. TIMESLIP_KEY
                daTimeSlip.UpdateCommand.Parameters.Add("@TIMESLIP_KEY", OdbcType.Int)
                daTimeSlip.UpdateCommand.Parameters(23).SourceColumn = "TIMESLIP_KEY"
                daTimeSlip.UpdateCommand.Transaction = daTimeSlip.InsertCommand.Transaction
            End Try
            Try
                daTimeSlip.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daTimeSlip.DeleteCommand = New OdbcCommand("DELETE TODOLISTTIMESLIP WHERE TIMESLIP_KEY = ?", TimeSlipConnection)
                daTimeSlip.DeleteCommand.Parameters.Add("@TIMESLIP_KEY", OdbcType.Int)
                daTimeSlip.DeleteCommand.Parameters(0).Value = "TIMESLIP_KEY"
                daTimeSlip.DeleteCommand.Transaction = daTimeSlip.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Schedule table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Schedule")
        End Try

        With oServObj
            If dsTimeSlip.Tables(0).Rows.Count > 0 Then '.gsel1.rowcount > 0 Then
                If dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).indexof("Signed") > 0 Then '"Signed"$.gsel1.dataray[.gsel1.list.listindex,2]
                    .p2Label5.Text = "Signed By"
                    .GSel2.gEdit.Text = "Revise"
                    .GSel2.gDelete.Enabled = UserIsSysAdmin
                Else
                    If dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).indexof("Revi") > 0 Then '"Revi"$.gsel1.dataray[.gsel1.list.listindex,2]
                        .p2Label5.Text = "Revised By"
                        .GSel2.gEdit.Text = "Edit"
                        .GSel2.gDelete.Enabled = True
                    Else
                        .p2Label5.Text = "Written By"
                        .GSel2.gEdit.Text = "Edit"
                        .GSel2.gDelete.Enabled = True
                    End If
                End If
                If dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).indexof("Revi") > 0 Then '"Revi"$.gsel1.dataray[.gsel1.list.listindex,2]
                    .p2Label6.Text = "Revised Date"
                Else
                    .p2Label6.Text = "Note Date"
                End If
            Else
                .GSel2.gEdit.Enabled = False
                .GSel2.gInsert.Enabled = True
                .GSel2.gDelete.Enabled = False
            End If
        End With 'oServObj

    End Sub 'LoadTimeSlipData
    Private Sub StartBillInfoTransaction()
        GetBillInfoConnection()
        BillInfoTrans = BillInfoConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        BillInfoCmd.Transaction = BillInfoTrans
        BillInfoTransCommitted = False
    End Sub
    Private Sub LoadBillingData()
        If BillInfoTransCommitted Then
            StartBillInfoTransaction()
        End If
        ' 0. 0 as wtfc, 
        ' 1. code1, 
        ' 2. code2, 
        ' 3. code3, 
        ' 4. progloc, 
        ' 5. progtype, 
        ' 6. prov_key, 
        ' 7. provider, 
        ' 8. reascomp, 
        ' 9. resp_key, 
        '10. ru, 
        '11. start, 
        '12. endd, 
        '13. status, 
        '14. title, 
        '15. bilprocedu, 
        '16. bilproduct, 
        '17. bilapproved, 
        '18. bildollaralloc, 
        '19. bildollarapprvd, 
        '20. bilunitcost, 
        '21. bilfreq, 
        '22. bilunitmsur, 
        '23. bilfundsrc, 
        '24. notes, 
        '25. bilprocmodi, 
        '26. subtitle, 
        '27. bilprockey, 
        '28. groupat_key, 
        Dim tqy As String
        'tqy = "select 0 as wtfc, code1, code2, code3, progloc, progtype, prov_key, provider, reascomp, resp_key, ru, convert(char(10),start,101) as start, convert(char(10),endd,101) as endd, status, title, bilprocedu, bilproduct, bilapproved, bildollaralloc, "
        tqy = "select 0 as wtfc, code1, code2, code3, progloc, progtype, prov_key, provider, reascomp, resp_key, ru, start, endd, status, title, bilprocedu, bilproduct, bilapproved, bildollaralloc, "
        tqy = tqy + "bildollarapprvd, bilunitcost, bilfreq, bilunitmsur, bilfundsrc, notes, bilprocmodi, subtitle, bilprockey, groupat_key, enroll_key from enroll where enroll_key="
        tqy = tqy + dsServObj.Tables(0).Rows(Math.Max(0, oServObj.GSel1.DataGrid.CurrentRowIndex))(dsServObj.Tables(0).Columns.Count - 1).ToString.Trim '(26).ToString.Trim
        'dimension this.dontpostcol[1,this.postcols]
        'this.dontpostcol[1]=True
        'With thisform.pageframe1.page3
        'If this.hasselect Then
        'End If
        Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daBillInfo)
        Try
            BillInfoCmd.CommandText = tqy
            daBillInfo.SelectCommand = BillInfoCmd
            daBillInfo.Fill(dsBillInfo, "BillInfo")
            Try
                daBillInfo.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert command for BillInfo", MsgBoxStyle.OkOnly)
            End Try
            Try
                daBillInfo.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create update command for BillInfo", MsgBoxStyle.OkOnly)
            End Try
            Try
                daBillInfo.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                'daBillInfo.DeleteCommand = New OdbcCommand("DELETE TODOLISTBillInfo WHERE BillInfo_KEY = ?", BillInfoConnection)
                'daBillInfo.DeleteCommand.Parameters.Add("@BillInfo_KEY", OdbcType.Int)
                'daBillInfo.DeleteCommand.Parameters(0).Value = "BillInfo_KEY"
                'daBillInfo.DeleteCommand.Transaction = daBillInfo.InsertCommand.Transaction
                MsgBox("Unable to create Delete command for BillInfo", MsgBoxStyle.OkOnly)
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Schedule table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Schedule")
        End Try

        'If Not dsBillInfo.Tables(0).Rows.Count > 0 Then
        '    Try
        '        .BindingContext(dsbillinfo.Tables("billinfo")).EndCurrentEdit()
        '        .BindingContext(dsbillinfo.Tables("billinfo")).Position = .BindingContext(dsbillinfo.Tables("billinfo")).Count - 1
        '        .BindingContext(dsbillinfo.Tables("billinfo")).AddNew()
        '        .BindingContext(dsbillinfo.Tables("billinfo")).Position = .BindingContext(dsbillinfo.Tables("billinfo")).Count - 1
        '        Dim NewRowDex As Integer = .BindingContext(dsbillinfo.Tables(0)).Position
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(0) = "" ' 0. objno, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(1) = "" ' 1. title, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(2) = "" ' 2. rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull,
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(3) = "" ' 3. so_state, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(4) = "" ' 4. '' as statdate,
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(5) = Now ' 5. startdate, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(6) = DateAdd(DateInterval.Month, 1, Now) ' 6. target, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(7) = #1/1/1900#   ' 7. completed, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(8) = Now ' 8. mon_begins, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(9) = DateAdd(DateInterval.Month, 1, Now) ' 9. mon_ending, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(10) = "" '10. objective, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(11) = 0 '11. cyclemon, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(12) = 0 '12. cycleday, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(13) = "" '13. notes, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(14) = userlast.Trim + "," + userfirst.Trim + " " + usermiddle.Trim '14. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle AS resfull, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(15) = "" '15. discipline, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(16) = userstafky '16. billinfo.resp_key, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(17) = True '17. in_review, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(18) = 0 '18. daycomp, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(19) = ""  '19. status, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(20) = True '20. usetimeslips, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(21) = True '21. objsignoff, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(22) = ""  '22. signature,
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(23) = #1/1/1900#    '23. signoffdate, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(24) = #1/1/1900#    '24. completed as wascomp, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(25) = #1/1/1900#    '25. executed, 
        '        dsbillinfo.Tables(0).Rows(NewRowDex)(26) = -1  '26. billinfo_key

        '        .gsel1.datagrid.CurrentRowIndex = .BindingContext(dsbillinfo.Tables("billinfo")).Count - 1
        '        .gsel1.datagrid.Refresh()
        '        .Refresh()
        '        dsBillInfo.Tables("billinfo").Rows(.gsel1.datagrid.CurrentRowIndex)(26) = GetaKey("billinfo")
        '    Catch ex As Exception

        '    End Try

        'End If

    End Sub 'LoadBillingData
    Private Sub ShowTSbillingFields()
        With oServObj
            'if .gsel1.dataray[max(1,.gsel1.list.listindex),18]="D" or .gsel1.dataray[max(1,.gsel1.list.listindex),18]="U" or .gsel1.dataray[max(1,.gsel1.list.listindex),18]="H"
            If .Gsel2.DataGrid.CurrentRowIndex >= 0 Then
                If dsTimeSlip.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(17) = "D" Or _
                   dsTimeSlip.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(17) = "U" Or _
                   dsTimeSlip.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(17) = "H" Then
                    .p2Label1.Visible = True
                    .p2Label2.Visible = True
                    .tsTimeIn.Visible = True
                    .tsTimeOut.Visible = True
                Else
                    .p2Label1.Visible = False
                    .p2Label2.Visible = False
                    .tsTimeIn.Visible = False
                    .tsTimeOut.Visible = False
                End If
                .p2Check2.Visible = dsTimeSlip.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(20) > 0 '.gsel1.dataray[max(1,.gsel1.list.listindex),21]>0
                .p2Check2.Checked = dsTimeSlip.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(20) > 0 '.gsel1.dataray[max(1,.gsel1.list.listindex),21]>0
                '.HTextBox6.Visible = .p2Check2.Visible
                .p2Modi2.Visible = .p2Check2.Visible
                .p2Text7.Visible = .p2Check2.Visible
                .p2Text6.Visible = .p2Check2.Visible
                .p2Combo4.Visible = .p2Check2.Visible
                .p2Label14.Visible = .p2Check2.Visible
                .p2Label13.Visible = .p2Check2.Visible
                .p2Label17.Visible = .p2Check2.Visible
                .p2Label15.Visible = .p2Check2.Visible
                .p2Label16.Visible = .p2Check2.Visible
                .Modi_Label.Visible = .p2Check2.Checked
                .DateTimePicker6.Visible = .p2Check2.Checked
                .p2Check3.Visible = .p2Check2.Checked
                .p2Label11.Visible = .p2Check2.Visible
                .HTextBox6.Visible = .p2Check2.Visible
                .p2Combo5.Visible = .p2Check2.Visible
                If .p2Check2.Visible Then
                    Dim ProcFound As Boolean = False
                    Dim z As Integer
                    For z = 0 To ProductCodes.GetUpperBound(0) 'alen(thisform.productcodes, 1)
                        'if trim(.gsel1.dataray[max(1,.gsel1.list.ListIndex),15])=trim(thisform.productcodes[z,2]) and trim(.gsel1.dataray[max(1,.gsel1.list.ListIndex),16])=trim(thisform.productcodes[z,3]) and trim(.gsel1.dataray[max(1,.gsel1.list.ListIndex),23])=trim(thisform.productcodes[z,4])
                        If dsTimeSlip.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(14) = ProductCodes(z).ProcCharge And _
                        dsTimeSlip.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(15).trim = ProductCodes(z).ProcDescription.Trim And _
                        dsTimeSlip.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(22).trim = ProductCodes(z).ProcModifer.Trim Then
                            .p2Combo4.SelectedIndex = z
                            '.p2Modi2.Refresh()
                            '.p2Text7.Refresh()
                            '.p2Text6.Refresh()
                            '.HTextBox6.Refresh()
                            ProcFound = True
                        End If
                    Next
                    If Not ProcFound Then
                        .p2Combo4.SelectedIndex = -1
                        '.p2Modi2.Refresh()
                        '.p2Text7.Refresh()
                        '.p2Text6.Refresh()
                        '.HTextBox6.Refresh()
                    End If
                End If
                If dsTimeSlip.Tables(0).Rows(IIf(.Gsel2.DataGrid.CurrentRowIndex >= 0, .Gsel2.DataGrid.CurrentRowIndex, 0))(11) > 0 Then
                    Dim skeyat As Integer
                    For skeyat = 0 To allStaff.GetUpperBound(0)
                        If allStaff(skeyat).StaffKey = dsTimeSlip.Tables(0).Rows(Math.Max(0, .Gsel2.DataGrid.CurrentRowIndex))(11) Then
                            .tsWrittenBy.SelectedIndex = skeyat
                            Exit For
                        End If
                    Next
                Else
                    .tsWrittenBy.SelectedIndex = -1
                End If
                .Gsel2.gInsert.Enabled = permitted("Todolisttimeslip", "Insert") And .check2.Checked
                .Gsel2.gEdit.Enabled = permitted("Todolisttimeslip", "Update") And .Gsel2.DataGrid.CurrentRowIndex >= 0
                .Gsel2.gDelete.Enabled = permitted("Todolisttimeslip", "Delete") And .Gsel2.DataGrid.CurrentRowIndex >= 0
            Else
                .p2Label1.Visible = False
                .p2Label2.Visible = False
                .tsTimeIn.Visible = False
                .tsTimeOut.Visible = False
                .p2Check2.Visible = False
                '.HTextBox6.Visible = .p2Check2.Visible
                .p2Modi2.Visible = .p2Check2.Visible
                .p2Text7.Visible = .p2Check2.Visible
                .p2Text6.Visible = .p2Check2.Visible
                .p2Combo4.Visible = .p2Check2.Visible
                .p2Label14.Visible = .p2Check2.Visible
                .p2Label13.Visible = .p2Check2.Visible
                .p2Label17.Visible = .p2Check2.Visible
                .p2Label15.Visible = .p2Check2.Visible
                .p2Label16.Visible = .p2Check2.Visible
                .Modi_Label.Visible = .p2Check2.Checked
                .DateTimePicker6.Visible = .p2Check2.Checked
                .p2Check3.Visible = .p2Check2.Checked
                .p2Label11.Visible = .p2Check2.Visible
                .HTextBox6.Visible = .p2Check2.Visible
                .p2Combo5.Visible = .p2Check2.Visible
                .tsWrittenBy.SelectedIndex = -1
                .Gsel2.gInsert.Enabled = permitted("Todolisttimeslip", "Insert") And .check2.Checked
                .Gsel2.gEdit.Enabled = False
                .Gsel2.gDelete.Enabled = False
            End If
        End With

    End Sub 'ShowTSbillingFields
    Private Sub CycleMe()
        Dim zed As Integer
        InCycleMe = True
        With oServObj 'thisform.pageframe1.page1
            If dsServObj.Tables(0).Rows.Count = 0 Then '.gsel1.rowcount = 0 Then
                .Combo2.Text = ""
                .Spinner1.Visible = True
                .Combo3.Visible = True
                .Label11.Visible = True
                .Label12.Visible = True
                .soCoversFrom.Visible = True
                .soCoversThru.Visible = True
                ReDim FreqRay(2)
                FreqRay(0) = "Every"
                FreqRay(1) = "As Necessary"
                FreqRay(2) = "Once"
                .Combo2.Items.Clear()
                For zed = 0 To FreqRay.GetUpperBound(0)
                    .Combo2.Items.Add(FreqRay(zed))
                Next
                '.Combo2.DataSource = FreqRay
                ReDim MonDays(3)
                MonDays(0) = "Month"
                MonDays(1) = "Months"
                MonDays(2) = "Day"
                MonDays(3) = "Days"
                .Combo3.Items.Clear()
                For zed = 0 To MonDays.GetUpperBound(0)
                    .Combo3.Items.Add(MonDays(zed))
                Next
                '.Combo3.DataSource = MonDays
                .Combo3.Text = ""
            ElseIf dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) = 0 And dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12) = 0 Then
                'elseif .gsel1.dataray[.gsel1.list.listindex,12]=-1 and .gsel1.dataray[.gsel1.list.listindex,13]=-1
                For zed = 0 To FreqRay.GetUpperBound(0)
                    If FreqRay(zed) = "As Necessary" Then
                        .Combo2.SelectedIndex = zed
                        Exit For
                    End If
                Next
                '.Combo2.Text = "As Necessary"
                .Spinner1.Visible = False
                .Combo3.Visible = False
                .Label11.Visible = False
                .Label12.Visible = False
                .soCoversFrom.Visible = False
                .soCoversThru.Visible = False
            ElseIf dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12) = 0 And dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) > 0 Then
                'elseif .gsel1.dataray[.gsel1.list.listindex,13]=0 and .gsel1.dataray[.gsel1.list.listindex,12] > 0
                For zed = 0 To FreqRay.GetUpperBound(0)
                    If FreqRay(zed) = "Every" Then
                        .Combo2.SelectedIndex = zed
                        Exit For
                    End If
                Next
                '.Combo2.Text = "Every"
                .Spinner1.Visible = True
                '.spinner1.value=thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,12]
                .Spinner1.Value = dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11)
                .Combo3.Visible = True
                .Label11.Visible = True
                .Label12.Visible = True
                .soCoversFrom.Visible = True
                .soCoversThru.Visible = True
                'if .gsel1.dataray[.gsel1.list.listindex,12]=1
                ReDim MonDays(1)
                If dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) = 1 Then
                    MonDays(0) = "Month"
                    MonDays(1) = "Day"
                    .Combo3.Items.Clear()
                Else
                    MonDays(0) = "Months"
                    MonDays(1) = "Days"
                    .Combo3.Items.Clear()
                End If
                For zed = 0 To MonDays.GetUpperBound(0)
                    .Combo3.Items.Add(MonDays(zed))
                Next
                .Combo3.SelectedIndex = 0
                'elseif .gsel1.dataray[.gsel1.list.listindex,12]=0 and .gsel1.dataray[.gsel1.list.listindex,13] > 0
            ElseIf dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) = 0 And dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12) > 0 Then
                For zed = 0 To FreqRay.GetUpperBound(0)
                    If FreqRay(zed) = "Every" Then
                        .Combo2.SelectedIndex = zed
                        Exit For
                    End If
                Next
                '.Combo2.Text = "Every"
                .Spinner1.Visible = True
                '.spinner1.value=thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,13]
                .Spinner1.Value = dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12)
                .Combo3.Visible = True
                .Label11.Visible = True
                .Label12.Visible = True
                .soCoversFrom.Visible = True
                .soCoversThru.Visible = True
                'if .gsel1.dataray[.gsel1.list.listindex,13]=1
                ReDim MonDays(1)
                If dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12) = 1 Then
                    MonDays(0) = "Month"
                    MonDays(1) = "Day"
                    .Combo3.Items.Clear()
                Else
                    MonDays(0) = "Months"
                    MonDays(1) = "Days"
                    .Combo3.Items.Clear()
                End If
                For zed = 0 To MonDays.GetUpperBound(0)
                    .Combo3.Items.Add(MonDays(zed))
                Next
                .Combo3.SelectedIndex = 0
                'elseif .gsel1.dataray[.gsel1.list.listindex,13]=0 and .gsel1.dataray[.gsel1.list.listindex,12]=0
            ElseIf dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12) = 0 And dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) = 0 Then
                For zed = 0 To FreqRay.GetUpperBound(0)
                    If FreqRay(zed) = "Once" Then
                        .Combo2.SelectedIndex = zed
                        Exit For
                    End If
                Next
                '.Combo2.Text = "Once"
                .Spinner1.Visible = False
                .Combo3.Visible = False
                .Label11.Visible = False
                .Label12.Visible = False
                .soCoversFrom.Visible = False
                .soCoversThru.Visible = False
            Else
                '.Combo2.Text = ""
                '.Combo2.SelectedIndex = -1
                .Spinner1.Visible = True
                .Spinner1.Value = 12
                .Combo3.Visible = True
                .Label11.Visible = True
                .Label12.Visible = True
                .soCoversFrom.Visible = True
                .soCoversThru.Visible = True
                ReDim FreqRay(2)
                FreqRay(0) = "Every"
                FreqRay(1) = "As Necessary"
                FreqRay(2) = "Once"
                .Combo2.Items.Clear()
                For zed = 0 To FreqRay.GetUpperBound(0)
                    .Combo2.Items.Add(FreqRay(zed))
                Next
                .Combo2.SelectedIndex = 0
                '.Combo2.DataSource = FreqRay
                ReDim MonDays(3)
                MonDays(0) = "Month"
                MonDays(1) = "Months"
                MonDays(2) = "Day"
                MonDays(3) = "Days"
                .Combo3.Items.Clear()
                For zed = 0 To MonDays.GetUpperBound(0)
                    .Combo3.Items.Add(MonDays(zed))
                Next
                '.Combo3.DataSource = MonDays
                '.Combo3.Text = ""
                .Combo3.SelectedIndex = -1
            End If
        End With
        InCycleMe = False
    End Sub 'CycleMe
    Private Sub CycleRefresh()
        'With thisform.pageframe1.page1
        With oServObj
            If .Combo2.Text = "Every" Then
                .Spinner1.Visible = True
                .Combo3.Visible = True
                .soCoversFrom.Visible = True
                .soCoversThru.Visible = True
                .Label11.Visible = True
                .Label12.Visible = True
                If .Spinner1.Value = 0 Then
                    .Spinner1.Value = 12
                End If
                If .Combo3.Text = "Day" Or .Combo3.Text = "Days" Then
                    dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12) = .Spinner1.Value '.gsel1.dataray[.gsel1.list.listindex,13]=.spinner1.value
                    dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) = 0 '.gsel1.dataray[.gsel1.list.listindex,12]=0
                Else
                    dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) = .Spinner1.Value '.gsel1.dataray[.gsel1.list.listindex,12]=.spinner1.value
                    dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12) = 0 '.gsel1.dataray[.gsel1.list.listindex,13]=0
                End If
            ElseIf .Combo2.Text = "As Necessary" Then
                .Spinner1.Visible = False
                .Combo3.Visible = False
                .soCoversFrom.Visible = False
                .soCoversThru.Visible = False
                .Label11.Visible = False
                .Label12.Visible = False
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12) = -1 '.gsel1.dataray[.gsel1.list.listindex,13]=-1
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) = -1 '.gsel1.dataray[.gsel1.list.listindex,12]=-1
            ElseIf .Combo2.Text = "Once" Then
                .Spinner1.Visible = False
                .Combo3.Visible = False
                .soCoversFrom.Visible = False
                .soCoversThru.Visible = False
                .Label11.Visible = False
                .Label12.Visible = False
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12) = 0 '.gsel1.dataray[.gsel1.list.listindex,13]=0
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) = 0 '.gsel1.dataray[.gsel1.list.listindex,12]=0
            End If
        End With
    End Sub 'CycleRefresh
    Private Sub WasCompleted()

        With oServObj
            Dim diffdays As Integer
            'With thisform.pAGEFRAME1.page1
            diffdays = dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(18) '.gsel1.dataray[.gsel1.list.listindex,19]
            Dim foundit As Boolean = False
            Dim dodupeone As Boolean = False
            'do getconn
            'With thisform.pAGEFRAME1.page1.gsel1
            Dim sobjn As String = dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(0) '.dataray[.list.listindex,1]
            Dim isevery As Boolean = dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) > 0 Or dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12) > 0 '.dataray[.list.listindex,12]>0 or  .dataray[.list.listindex,13]>0
            Dim targnow As Date = dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(6)  '.dataray[.list.listindex,7]
            Dim starton1st As Boolean = DatePart(DateInterval.Day, dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(6)) = 1 And dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) > 0 'day(ctod(.dataray[.list.listindex,6]))=1 and  .dataray[.list.listindex,12]>0 and  .dataray[.list.listindex,13]=0
            Dim newtarg As Date = IIf(dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) > 11 Or dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12) > 350, DateAdd(DateInterval.Day, 1, dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(7)), DateAdd(DateInterval.Day, 1, targnow)) '.dataray[.list.listindex,12]>11 or  .dataray[.list.listindex,13]>350,ctod(.dataray[.list.listindex,8])+1,ctod(targnow)+1)
            Dim backstart As Date = DateAdd(DateInterval.Day, dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(18) * -1, newtarg) 'newtarg-.dataray[.list.listindex,19]
            If dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) > 0 Then '.dataray[.list.listindex,12]>0
                Dim dayoffset As Integer = DatePart(DateInterval.Day, newtarg) - 1
                newtarg = firstday(newtarg, dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) - 1)
                newtarg = DateAdd(DateInterval.Day, dayoffset, newtarg)
            End If
            If isevery Then
                dodupeone = True
            End If
            If dodupeone Then
                Dim a As Integer = dsServObj.Tables(0).Rows.Count - 1 'alen(.dataray, 1)
                Dim mclifull As String = dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(2).trim '.dataray[.list.listindex,3]
                Dim monend As Date = #1/1/1900#
                Dim monbegin As Date = IIf(#1/1/1900# <> dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(8), DateAdd(DateInterval.Day, 1, dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(9)), #1/1/1900#) '.dataray[.list.listindex,9],dtoc(ctod(.dataray[.list.listindex,10])+1),"")
                If dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) > 0 Or dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12) > 0 Then '.dataray[.list.listindex,12]>0 or .dataray[.list.listindex,13]>0
                    monend = IIf(#1/1/1900# <> dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(9), IIf(dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) > 0, DateAdd(DateInterval.Month, dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11), dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(9)), DateAdd(DateInterval.Day, dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12), dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(9))), #1/1/1900#) '.dataray[.list.listindex,10],iif(.dataray[.list.listindex,12]>0,dtoc(gomonth(ctod(.dataray[.list.listindex,10]),.dataray[.list.listindex,12])),dtoc(ctod(.dataray[.list.listindex,10])+.dataray[.list.listindex,13])),"")
                    If "" <> monend Then
                        If DatePart(DateInterval.Day, DateAdd(DateInterval.Day, 1, dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(9))) = 1 Then 'day(ctod(.dataray[.list.listindex,10])+1)=1
                            Do While DatePart(DateInterval.Day, DateAdd(DateInterval.Day, 1, monend)) <> 1 'Day(ctod(monend) + 1) <> 1
                                monend = DateAdd(DateInterval.Day, 1, monend) 'dtoc(ctod(monend) + 1)
                            Loop '    enddo()
                        End If
                    End If
                End If
                'start=iif(""<>monend,dtoc(ctod(monend)+1),iif(.dataray[.list.listindex,12]>0,dtoc(gomonth(ctod(.dataray[.list.listindex,6]),.dataray[.list.listindex,12])),dtoc(ctod(.dataray[.list.listindex,6])+.dataray[.list.listindex,13])))
                Dim start As Date = IIf(#1/1/1900# <> monend, DateAdd(DateInterval.Day, 1, monend), IIf(dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) > 0, DateAdd(DateInterval.Month, dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11), dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11)), DateAdd(DateInterval.Day, dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12), dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(5))))
                'newdaycomp=iif(day(ctod(.dataray[.list.listindex,7]))-day(ctod(.dataray[.list.listindex,6]))>0,day(ctod(.dataray[.list.listindex,7]))-day(ctod(.dataray[.list.listindex,6])),1)
                Dim newdaycomp As Integer = IIf(DatePart(DateInterval.Day, dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(6)) - DatePart(DateInterval.Day, dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(5)) > 0, DatePart(DateInterval.Day, dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(6)) - DatePart(DateInterval.Day, dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(5)), 1)
                tdate = DateAdd(DateInterval.Day, newdaycomp, start)
                Dim olddex As Integer = .Gsel1.DataGrid.CurrentRowIndex
                With oServObj
                    Try
                        .BindingContext(dsServObj.Tables("ServObj")).EndCurrentEdit()
                        .BindingContext(dsServObj.Tables("ServObj")).Position = .BindingContext(dsServObj.Tables("ServObj")).Count - 1
                        .BindingContext(dsServObj.Tables("ServObj")).AddNew()
                        .BindingContext(dsServObj.Tables("ServObj")).Position = .BindingContext(dsServObj.Tables("ServObj")).Count - 1
                        .Gsel1.DataGrid.CurrentRowIndex = .BindingContext(dsServObj.Tables("ServObj")).Count - 1
                        .Gsel1.DataGrid.Refresh()
                        .Refresh()
                        dsServObj.Tables("ServObj").Rows(.Gsel1.DataGrid.CurrentRowIndex)(26) = GetaKey("ServObj")
                    Catch ex As Exception

                    End Try
                End With 'oServObj
                a = a + 1
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(0) = dsServObj.Tables(0).Rows(olddex)(0)
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(1) = dsServObj.Tables(0).Rows(olddex)(1)
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(2) = mclifull
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(3) = "Original"
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(4) = ""
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(5) = start
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(6) = tdate
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(7) = ""
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(8) = monbegin
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(9) = monend
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(10) = dsServObj.Tables(0).Rows(olddex)(10)
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(11) = dsServObj.Tables(0).Rows(olddex)(11)
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(12) = dsServObj.Tables(0).Rows(olddex)(12)
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(13) = ""
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(14) = dsServObj.Tables(0).Rows(olddex)(14)
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(15) = dsServObj.Tables(0).Rows(olddex)(15)
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(16) = dsServObj.Tables(0).Rows(olddex)(16)
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(17) = dsServObj.Tables(0).Rows(olddex)(17)
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(18) = newdaycomp
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(19) = 0
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(20) = dsServObj.Tables(0).Rows(olddex)(20)
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(21) = dsServObj.Tables(0).Rows(olddex)(21)
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(22) = ""
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(23) = ""
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(24) = ""
                dsServObj.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(25) = #1/1/1900#
            End If
        End With
    End Sub 'WasCompleted
    Private Function GetServObjConnection() As OdbcConnection
        Try
            ServObjConnection.Open()
            ServObjCmd = ServObjConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return ServObjConnection
    End Function 'GetServObjConnection
    Private Function GetTimeSlipConnection() As OdbcConnection
        Try
            TimeSlipConnection.Open()
            TimeSlipCmd = TimeSlipConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return TimeSlipConnection
    End Function 'GetTimeSlipConnection
    Private Function GetBillInfoConnection() As OdbcConnection
        Try
            BillInfoConnection.Open()
            BillInfoCmd = BillInfoConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return BillInfoConnection
    End Function 'GetBillInfoConnection
    Private Sub PerformLogicBindings()
        With oServObj
            AddHandler .check2.CheckedChanged, AddressOf ActionOn_check2_CheckedChanged
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel1_DataGrid_CurrentCellChanged
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_OK_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel2.gInsert.Click, AddressOf ActionOn_Gsel2_Insert_Click
            AddHandler .GSel2.gEdit.Click, AddressOf ActionOn_Gsel2_Edit_Click
            AddHandler .GSel2.gDelete.Click, AddressOf ActionOn_Gsel2_Delete_Click
            AddHandler .GSel2.gOK.Click, AddressOf ActionOn_Gsel2_OK_Click
            AddHandler .GSel2.gCancel.Click, AddressOf ActionOn_Gsel2_Cancel_Click
            AddHandler .soText1.TextChanged, AddressOf ActionOn_soText1_TextChanged
            AddHandler .soStart.Validating, AddressOf ActionOn_soStart_Validating
            AddHandler .soTarget.ValueChanged, AddressOf ActionOn_soTarget_ValueChanged
            AddHandler .soCompleted.Validating, AddressOf ActionOn_soCompleted_Validating
            AddHandler .soResponsible.SelectedIndexChanged, AddressOf ActionOn_soResponsible_SelectedIndexChanged
            AddHandler .soNotes.KeyPress, AddressOf ActionOn_soNotes_KeyPress
            AddHandler .soCoversFrom.Validating, AddressOf ActionOn_soCoversFrom_Validating
            AddHandler .soCoversThru.Validating, AddressOf ActionOn_soCoversThru_Validating
            AddHandler .GSel2.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel2_DataGrid_CurrentCellChanged
            AddHandler .tsTimeOut.LostFocus, AddressOf ActionOn_tsTimeOut_LostFocus
            AddHandler .tsNoteDate.Validating, AddressOf ActionOn_tsNoteDate_Validating
            AddHandler .tsCoversThrough.Validating, AddressOf ActionOn_tsCoversThrough_Validating
            AddHandler .soText2.GotFocus, AddressOf ActionOn_soText2_GotFocus
            AddHandler .soInstructions.GotFocus, AddressOf ActionOn_soInstructions_GotFocus
            AddHandler .soNotes.GotFocus, AddressOf ActionOn_soNotes_GotFocus
            AddHandler .tsNotes.GotFocus, AddressOf ActionOn_tsNotes_GotFocus
            AddHandler .TabPage3.Click, AddressOf ActionOn_TabPage3_Click
            AddHandler .p2Check2.CheckedChanged, AddressOf ActionOn_p2Check2_CheckedChanged
            'AddHandler .p2Combo1.SelectedIndexChanged, AddressOf ActionOn_ComboBox2_SelectedIndexChanged
            AddHandler .p2Check1.CheckedChanged, AddressOf ActionOn_CheckBox1_CheckedChanged
            AddHandler .p2Check3.CheckedChanged, AddressOf ActionOn_p2Check3_CheckedChanged
            AddHandler .provider_combo.SelectedIndexChanged, AddressOf ActionOn_Provider_Combo_SelectedIndexChanged
            AddHandler .combo4.SelectedIndexChanged, AddressOf ActionOn_Combo4_SelectedIndexChanged
            AddHandler .p3Combo1.SelectedIndexChanged, AddressOf ActionOn_p3Combo1_SelectedIndexChanged
            AddHandler .p3Combo2.SelectedIndexChanged, AddressOf ActionOn_p3Combo2_SelectedIndexChanged
            AddHandler .p3Combo3.SelectedIndexChanged, AddressOf ActionOn_p3Combo3_SelectedIndexChanged
            AddHandler .Button1.Click, AddressOf ActionOn_Button1_Click
            AddHandler .Button2.Click, AddressOf ActionOn_Button2_Click
            AddHandler .Combo2.SelectedIndexChanged, AddressOf ActionOn_Combo2_SelectedIndexChanged
            AddHandler .p2Check1.CheckedChanged, AddressOf ActionOn_p2Check1_CheckedChanged
            AddHandler .p2Combo1.SelectedIndexChanged, AddressOf ActionOn_p2Combo1_SelectedIndexChanged
            AddHandler .p2Combo4.SelectedIndexChanged, AddressOf ActionOn_p2Combo4_SelectedIndexChanged
            AddHandler .tsWrittenBy.SelectedIndexChanged, AddressOf ActionOn_tsWrittenBy_SelectedIndexChanged
            AddHandler .progtype_Combo.SelectedIndexChanged, AddressOf ActionOn_ProgType_Combo_SelectedIndexChanged
            AddHandler .progloc_combo.SelectedIndexChanged, AddressOf ActionOn_ProgLoc_combo_SelectedIndexChanged
            AddHandler .ru_combo.SelectedIndexChanged, AddressOf ActionOn_RuCombo_SelectedIndexChanged
            AddHandler .status_Combo.SelectedIndexChanged, AddressOf ActionOn_Status_Combo_SelectedIndexChanged
            AddHandler .Combo3.SelectedIndexChanged, AddressOf ActionOn_Combo3_SelectedIndexChanged
            AddHandler .p3Check1.CheckedChanged, AddressOf ActionOn_p3Check1_CheckedChanged
            AddHandler .title_Text.GotFocus, AddressOf ActionOn_Title_Text_GotFocus
            AddHandler .subtitle_Text.GotFocus, AddressOf ActionOn_Subtitle_Text_GotFocus
            AddHandler .HTextBox1.GotFocus, AddressOf ActionOn_HTextBox1_GotFocus
            AddHandler .soText1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .soStart.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .soTarget.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .soCompleted.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .soResponsible.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .soCoversFrom.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .soCoversThru.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .tsTimeOut.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .tsTimeIn.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .tsNoteDate.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .tsCoversThrough.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .provider_combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .combo4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p3Combo1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p3Combo2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p3Combo3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Combo1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Combo4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .tsWrittenBy.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .progtype_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .progloc_combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .ru_combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .status_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .soStatus.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Spinner1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .soDiscipline.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .check2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .check3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .DateTimePicker5.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .tsTimeIn.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .tsUnits.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Text6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .DateTimePicker6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Check3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Text7.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Modi2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p2Combo5.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .p3Check1.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oServObj
    End Sub

    Friend Sub ActionOn_check2_CheckedChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            If .check2.Checked = True Then
                LoadTimeSlipData() '.dataload()
                .TabPage2.Enabled = True 'thisform.pageframe1.page2.Enabled=true
            Else
                .TabPage2.Enabled = False 'thisform.pageframe1.page2.Enabled=false
            End If
        End With

    End Sub 'ActionOncheck2_CheckedChanged
    Friend Sub ActionOn_Gsel1_DataGrid_CurrentCellChanged _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        With oServObj
            .GSel2.DataGrid.CaptionText = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(0).trim + " - " + dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(1).trim
            .BindingContext(dsTimeSlip.Tables("TimeSlip")).EndCurrentEdit()
            daTimeSlip.Update(dsTimeSlip.Tables("TimeSlip"))
            dsTimeSlip.Clear()
            If .check2.Checked = True Then
                LoadTimeSlipData() '.dataload()
                .TabPage2.Enabled = True 'thisform.pageframe1.page2.Enabled=true
            Else
                .TabPage2.Enabled = False 'thisform.pageframe1.page2.Enabled=false
            End If

            If dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(16) > 0 Then
                Dim skeyat As Integer
                For skeyat = 0 To allStaff.GetUpperBound(0)
                    If allStaff(skeyat).StaffKey = dsServObj.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(16) Then
                        .soResponsible.SelectedIndex = skeyat
                        Exit For
                    End If
                Next
            Else
                .soResponsible.SelectedIndex = -1
            End If

            'With thisform.pAGEFRAME1.page1
            If dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3).indexof("Superseded") >= 0 Then '$.gsel1.dataray[max(1,.gsel1.list.listindex),4]
                .GSel1.gEdit.Enabled = False
                .GSel1.gDelete.Enabled = UserIsSysAdmin
                .GSel1.gInsert.Enabled = True
                .TabPage2.Enabled = False
            ElseIf "" <> dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(22).trim Then '.gsel1.dataray[max(1,.gsel1.list.ListIndex),23]
                .Label3.Text = "Signed By"
                .GSel1.gEdit.Text = "Revise"
                .GSel1.gEdit.Enabled = True
                .GSel1.gDelete.Enabled = UserIsSysAdmin
                .GSel1.gInsert.Enabled = False
                .GSel2.gInsert.Enabled = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(20)
                .GSel2.gEdit.Enabled = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(20)
                'elseif ""=trim(.gsel1.dataray[max(1,.gsel1.list.ListIndex),23]) and  ctod(.gsel1.dataray[max(1,.gsel1.list.listindex),8])>ctod('01/01/1900') and  .gsel1.dataray[max(1,.gsel1.list.listindex),22]
            ElseIf "" = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(22) _
               And dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(7) > #1/1/1900# _
               And dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(21) Then
                .Label3.Text = "Responsible"
                .GSel1.gEdit.Text = "Revise"
                .GSel1.gEdit.Enabled = True
                .GSel1.gDelete.Enabled = UserIsSysAdmin
                .GSel2.gInsert.Enabled = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(20)
                .GSel2.gEdit.Enabled = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(20)
            Else
                .Label3.Text = "Responsible"
                .GSel1.gEdit.Text = "Edit"
                .GSel1.gEdit.Enabled = True
                .GSel1.gInsert.Enabled = True
                .GSel1.gDelete.Enabled = True
                .GSel2.gInsert.Enabled = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(20)
                .GSel2.gEdit.Enabled = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(20)
            End If
        End With 'oServObj
        CycleMe()
    End Sub 'ActionOnDataGrid1_CurrentCellChanged
    Private Sub soEnabler _
            (ByVal param As Boolean)

        With oServObj
            .Gsel1.DataGrid.ReadOnly = Not param
            .Gsel1.DataGrid.AllowNavigation = Not param
            .Gsel1.DataGrid.Enabled = Not param
            .soInstructions.ReadOnly = Not param
            .soNotes.ReadOnly = Not param
            If param Then
                .soInstructions.BackColor = ActiveBackColor
                .soInstructions.ForeColor = ActiveForeColor
                .soNotes.BackColor = ActiveBackColor
                .soNotes.ForeColor = ActiveForeColor
            Else
                .soInstructions.BackColor = DisabledBackColor
                .soInstructions.ForeColor = DisabledForeColor
                .soNotes.BackColor = DisabledBackColor
                .soNotes.ForeColor = DisabledForeColor
            End If
            .soCompleted.Enabled = param
            .soCoversFrom.Enabled = param
            .soCoversThru.Enabled = param
            .soDiscipline.Enabled = param
            .soResponsible.Enabled = param
            .soReviewCheck.Enabled = param
            .soStart.Enabled = param
            .soStatus.Enabled = param
            .soTarget.Enabled = param
            .soText1.Enabled = param
            .soText2.Enabled = param
            .Spinner1.Enabled = param
            .Combo2.Enabled = param
            .check2.Enabled = param
            .check3.Enabled = param
            .Combo3.Enabled = param
        End With
    End Sub 'soEnabler
    Private Sub tsEnabler _
            (ByVal param As Boolean)

        With oServObj
            .Gsel2.DataGrid.ReadOnly = Not param
            .Gsel2.DataGrid.AllowNavigation = Not param
            .Gsel2.DataGrid.Enabled = Not param
            .tsNotes.ReadOnly = Not param
            If param Then
                .tsNotes.BackColor = ActiveBackColor
                .tsNotes.ForeColor = ActiveForeColor
            Else
                .tsNotes.BackColor = DisabledBackColor
                .tsNotes.ForeColor = DisabledForeColor
            End If
            .tsCoversThrough.Enabled = param
            .tsNoteDate.Enabled = param
            .tsTimeIn.Enabled = param
            .tsTimeOut.Enabled = param
            .tsUnits.Enabled = param
            .tsWrittenBy.Enabled = param
            .p2Combo4.Enabled = param
            .p2Combo1.Enabled = param
            '.DateTimePicker6.Enabled = param
            '.DateTimePicker3.Enabled = param
            .p2Check3.Enabled = param
            .p2Check1.Enabled = param
        End With

    End Sub
    Private Sub biEnabler _
            (ByVal param As Boolean)

        With oServObj
            '.p3Check1.Enabled = param
            .p3Check2.Enabled = param
            '*.check3.enabled=param
            .title_Text.Enabled = param
            .subtitle_Text.Enabled = param
            .provider_combo.Enabled = param
            .status_Combo.Enabled = param
            .progtype_Combo.Enabled = param
            .ru_combo.Enabled = param
            .progloc_combo.Enabled = param
            '*.reascomp_Text.enabled=param
            '*.text9.enabled=param
            .combo4.Enabled = param
            '*.text1.enabled=param
            '*.text2.enabled=param
            .Text4.Enabled = param
            .DateTimePicker1.Enabled = param
            .DateTimePicker2.Enabled = param
            .Text12.Enabled = param
            .p3Combo1.Enabled = param
            .p3Combo2.Enabled = param
            .p3Combo3.Enabled = param
            .HTextBox1.ReadOnly = Not param
            If param Then
                .HTextBox1.ForeColor = ActiveForeColor
                .HTextBox1.BackColor = ActiveBackColor
            Else
                .HTextBox1.ForeColor = DisabledForeColor
                .HTextBox1.BackColor = DisabledBackColor
            End If
        End With 'oServObj
    End Sub

    Friend Sub ActionOn_Apply_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        Try
            oServObj.BindingContext(dsTimeSlip.Tables("TimeSlip")).EndCurrentEdit()
            daTimeSlip.Update(dsTimeSlip.Tables("TimeSlip"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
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
            TimeSlipTrans.Commit()
            TimeSlipTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save TimeSlip changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsTimeSlip.Tables("TimeSlip").Rows(oServObj.GSel2.DataGrid.CurrentRowIndex).AcceptChanges()

        Try
            oServObj.BindingContext(dsServObj.Tables("ServObj")).EndCurrentEdit()
            daServObj.Update(dsServObj.Tables("ServObj"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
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
            ServObjTrans.Commit()
            ServObjTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save ServObj changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsServObj.Tables("ServObj").Rows(oServObj.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()


        dropconn(TimeSlipConnection)
        dsTimeSlip.Clear()
        dropconn(ServObjConnection)
        dsServObj.Clear()
        LoadServObjData()
        LoadTimeSlipData()
        'If glcustom_calif Then
        '   do rebuild_tsi
        'endif

    End Sub 'ActionOnApplyClick

    Friend Sub ActionOn_Ok_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        Try
            oServObj.BindingContext(dsTimeSlip.Tables("TimeSlip")).EndCurrentEdit()
            daTimeSlip.Update(dsTimeSlip.Tables("TimeSlip"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try

        Try
            TimeSlipTrans.Commit()
            TimeSlipTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save TimeSlip changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try

        Try
            oServObj.BindingContext(dsServObj.Tables("ServObj")).EndCurrentEdit()
            daServObj.Update(dsServObj.Tables("ServObj"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try

        Try
            ServObjTrans.Commit()
            ServObjTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save ServObj changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        If FromGoals Or FromAssess Or FromRec Then
            'fromgoalssonum=thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,27]
            'observe=false
        End If
        'If glcustom_calif Then
        '   do rebuild_tsi
        'endif

        dsTimeSlip.Clear()
        dsTimeSlip.Dispose()
        dsTimeSlip = Nothing
        daTimeSlip.Dispose()
        daTimeSlip = Nothing
        dsServObj.Clear()
        dsServObj.Dispose()
        dsServObj = Nothing
        daServObj.Dispose()
        daServObj = Nothing

        oServObj.Visible = False

    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Cancel_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        TimeSlipTrans.Rollback()
        ServObjTrans.Rollback()
        dsTimeSlip.Clear()
        dsTimeSlip.Dispose()
        dsTimeSlip = Nothing
        daTimeSlip.Dispose()
        daTimeSlip = Nothing
        dsServObj.Clear()
        dsServObj.Dispose()
        dsServObj = Nothing
        daServObj.Dispose()
        daServObj = Nothing

        oServObj.Visible = False

    End Sub
    Friend Sub ActionOn_Gsel1_Insert_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        InEditOrInsert = True
        With oServObj
            inedit = 0
            .TabPage2.Enabled = False
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            Try
                .BindingContext(dsServObj.Tables("ServObj")).EndCurrentEdit()
                .BindingContext(dsServObj.Tables("ServObj")).Position = .BindingContext(dsServObj.Tables("ServObj")).Count - 1
                .BindingContext(dsServObj.Tables("ServObj")).AddNew()
                .BindingContext(dsServObj.Tables("ServObj")).Position = .BindingContext(dsServObj.Tables("ServObj")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsServObj.Tables(0)).Position
                dsServObj.Tables(0).Rows(NewRowDex)(0) = "" ' 0. objno, 
                dsServObj.Tables(0).Rows(NewRowDex)(1) = "" ' 1. title, 
                dsServObj.Tables(0).Rows(NewRowDex)(2) = "" ' 2. rtrim(clients.fname)+' '+ rtrim(clients.lname) as clifull,
                dsServObj.Tables(0).Rows(NewRowDex)(3) = "" ' 3. so_state, 
                dsServObj.Tables(0).Rows(NewRowDex)(4) = "" ' 4. '' as statdate,
                dsServObj.Tables(0).Rows(NewRowDex)(5) = Now ' 5. startdate, 
                dsServObj.Tables(0).Rows(NewRowDex)(6) = DateAdd(DateInterval.Month, 1, Now) ' 6. target, 
                dsServObj.Tables(0).Rows(NewRowDex)(7) = #1/1/1900#   ' 7. completed, 
                dsServObj.Tables(0).Rows(NewRowDex)(8) = Now ' 8. mon_begins, 
                dsServObj.Tables(0).Rows(NewRowDex)(9) = DateAdd(DateInterval.Month, 1, Now) ' 9. mon_ending, 
                dsServObj.Tables(0).Rows(NewRowDex)(10) = "" '10. objective, 
                dsServObj.Tables(0).Rows(NewRowDex)(11) = 0 '11. cyclemon, 
                dsServObj.Tables(0).Rows(NewRowDex)(12) = 0 '12. cycleday, 
                dsServObj.Tables(0).Rows(NewRowDex)(13) = "" '13. notes, 
                dsServObj.Tables(0).Rows(NewRowDex)(14) = userlast.Trim + "," + userfirst.Trim + " " + usermiddle.Trim '14. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle AS resfull, 
                dsServObj.Tables(0).Rows(NewRowDex)(15) = "" '15. discipline, 
                dsServObj.Tables(0).Rows(NewRowDex)(16) = userstafky '16. ServObj.resp_key, 
                dsServObj.Tables(0).Rows(NewRowDex)(17) = True '17. in_review, 
                dsServObj.Tables(0).Rows(NewRowDex)(18) = 0 '18. daycomp, 
                dsServObj.Tables(0).Rows(NewRowDex)(19) = ""  '19. status, 
                dsServObj.Tables(0).Rows(NewRowDex)(20) = True '20. usetimeslips, 
                dsServObj.Tables(0).Rows(NewRowDex)(21) = True '21. objsignoff, 
                dsServObj.Tables(0).Rows(NewRowDex)(22) = ""  '22. signature,
                dsServObj.Tables(0).Rows(NewRowDex)(23) = #1/1/1900#    '23. signoffdate, 
                dsServObj.Tables(0).Rows(NewRowDex)(24) = #1/1/1900#    '24. completed as wascomp, 
                dsServObj.Tables(0).Rows(NewRowDex)(25) = #1/1/1900#    '25. executed, 
                dsServObj.Tables(0).Rows(NewRowDex)(26) = -1  '26. servobj_key

                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsServObj.Tables("ServObj")).Count - 1
                .GSel1.DataGrid.Refresh()
                .Refresh()
                dsServObj.Tables("ServObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(26) = GetaKey("ServObj")
            Catch ex As Exception

            End Try
            If sins Then
                dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(19) = "Proposed"
            End If
            dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(11) = 1 '.dataray[.list.listindex,12]=1
            dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(12) = 0 '.dataray[.list.listindex,13]=0
            '.dataray[.list.listindex,3]=oClients.fields("clifull").value
            dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(2) = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex - 1)(2)
            .Spinner1.Value = 0
            soEnabler(True)
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With

    End Sub 'ActionOng1Insert_Click

    Friend Sub ActionOn_Gsel1_OK_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        InEditOrInsert = False
        With oServObj
            If "" <> .soText1.Text.Trim And "" <> .soText2.Text.Trim Then
                ' if the objective has been completed and the Objective Level Signoff check box is checked, sign the objective
                'With thisform.pAGEFRAME1.page1.gsel1
                If dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(21) And dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(7) > #1/1/1900# Then
                    If mblocksign Then
                        NotesToSignCount = NotesToSignCount + 1
                        'ReDim HoldNotesRay(NotesToSignRay.GetUpperBound(0)) ', 2)
                        'Dim mojo As Integer
                        'For mojo = 0 To notestosignray.GetUpperBound(0)
                        '    HoldNotesRay(mojo).title = NotesToSignRay(mojo).title
                        '    HoldNotesRay(mojo).notes = NotesToSignRay(mojo).notes
                        '    HoldNotesRay(mojo).type = NotesToSignRay(mojo).type
                        'Next
                        ReDim Preserve NotesToSignRay(NotesToSignCount)
                        'For mojo = 0 To holdnotesray.GetUpperBound(0)
                        '    notestosignray(mojo, 0) = holdnotesray(mojo, 0)
                        '    notestosignray(mojo, 1) = holdnotesray(mojo, 1)
                        '    notestosignray(mojo, 1) = holdnotesray(mojo, 2)
                        'Next
                        NotesToSignRay(NotesToSignRay.GetUpperBound(0)).title = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(1)
                        NotesToSignRay(NotesToSignRay.GetUpperBound(0)).notes = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(7)
                        NotesToSignRay(NotesToSignRay.GetUpperBound(0)).type = "SERVOBJ"
                    Else
                        Dim ServObjSignForm As ServObjSign
                        ServObjSignForm.ShowDialog()
                        If "" <> dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(22).trim Then 'trim(.dataray[.list.listindex,23])
                            dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(23) = Now '.dataray[.list.listindex,24]=dtoc(date())
                            If "" = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3).trim Then 'trim(.dataray[.list.listindex,4])
                                dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3) = "Original - Signed" '.dataray[.list.listindex,4]="Original - Signed"
                            Else
                                If dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3).indexof("Original") >= 0 Then '$.dataray[.list.listindex,4]
                                    '.dataray[.list.listindex,4]="Original - Signed"
                                    dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3) = "Original - Signed"
                                Else
                                    If dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3).indexof("Revision") >= 0 Then '$.dataray[.list.listindex,4]
                                        '.dataray[.list.listindex,4]="Original - Signed"
                                        dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3) = "Original - Signed"
                                    End If
                                End If
                            End If
                        Else
                            If dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3).indexof("Original") >= 0 Then '$.dataray[.list.listindex,4]
                                dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3) = "Original - Completed"
                            Else
                                If dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3).indexof("Revision") >= 0 Then '$.dataray[.list.listindex,4]
                                    dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3) = "Revision - Completed"
                                End If
                            End If
                        End If
                    End If
                Else
                    If dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3).indexof("Completed") >= 0 Then '$.dataray[.list.listindex,4] or "Signed"$.dataray[.list.listindex,4]
                        If dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3).indexof("Original") >= 0 Then '$.dataray[.list.listindex,4]
                            dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3) = "Original"
                        Else
                            dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3) = "Revision"
                        End If
                    End If
                    If Not dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(21) Then '.dataray[.list.listindex,22]
                        If dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(7) > #1/1/1900# Then
                            If dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3).indexof("Original") >= 0 Then '$.dataray[.list.listindex,4]
                                dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3) = "Original - Completed"
                            End If
                        End If
                    End If
                End If
                If dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(7) > #1/1/1900# And dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(21) Then '.dataray[.list.ListIndex,22]
                    dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(25) = Now '.dataray[.list.ListIndex,26]=datetime()
                    dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(4) = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(25) '.dataray[.list.listindex,5]=ttoc(.dataray[.list.ListIndex,26])
                End If
                'With thisform.pAGEFRAME1.page1.gsel1
                'if ""=trim(.dataray[.list.listindex,25]) and  ""<>trim(.dataray[.list.listindex,8])
                If #1/1/1900# = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(24) And #1/1/1900# <> dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(7) Then
                    WasCompleted()
                End If
                'With this.parent
                '.dataray[.list.listindex,19]=iif(day(ctod(.dataray[.list.listindex,7]))-day(ctod(.dataray[.list.listindex,6]))>0,day(ctod(.dataray[.list.listindex,7]))-day(ctod(.dataray[.list.listindex,6])),1)
                'if .dataray[.list.listindex,17]<>.beforeimage[.list.listindex,17]
                '  wc=servobjchangegrants(thisform, openclikey, .dataray[.list.listindex,27], .beforeimage[.list.listindex,17], .dataray[.list.listindex,17])
                If FromAssess Or FromGoals Or FromRec Then
                    .btnOK.Enabled = True
                    .btnApply.Enabled = True
                    .btnCancel.Enabled = True
                End If
                dsServObj.Tables("ServObj").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                daServObj.Update(dsServObj.Tables("ServObj"))
                .GSel1.gEdit.Text = "Edit"
                .GSel1.gDelete.Visible = True
                .GSel1.gInsert.Visible = True
                .GSel1.gEdit.Visible = True
                .GSel1.gOK.Visible = False
                .GSel1.gCancel.Visible = False
                .GSel1.gInsert.Enabled = permitted("ServObj", "Insert")
                .GSel1.gEdit.Enabled = permitted("ServObj", "Update")
                .GSel1.gDelete.Enabled = permitted("ServObj", "Delete")
                soEnabler(False)
                CycleMe()
                inedit = 1
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("The Objective Number and Title fields must be filled out" + Chr(13) + "in order to insert this record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    Dim f As System.EventArgs
                    ActionOn_Gsel1_Cancel_Click(Me, f)
                End If
            End If
            sins = False
            'With thisform.paGEFRAME1.page2
            If .check2.Checked Then 'thisform.pageframe1.page1.check2.Value Then
                .TabPage2.Enabled = True
                .GSel2.gInsert.Enabled = True
                LoadTimeSlipData()
            Else
                .TabPage2.Enabled = False
            End If
            'if ctod(thisform.pageframe1.page1.gsel1.dataray(thisform.pageframe1.page1.gsel1.list.ListIndex,8))>ctod('01/01/1900') and  thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,22]
            If dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(7) > #1/1/1900# _
            And dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(21) Then
                .GSel1.gEdit.Text = "Revise"
                .GSel1.gDelete.Enabled = UserIsSysAdmin
            Else
                .GSel1.gEdit.Text = "Edit"
            End If
            inrevision = False
        End With 'oServObj

    End Sub 'ActionOng1OK_Click 

    Friend Sub ActionOn_Gsel1_Cancel_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            InEditOrInsert = False
            .BindingContext(dsServObj.Tables("ServObj")).CancelCurrentEdit()
            dsServObj.Tables("ServObj").Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsServObj.Tables("ServObj").Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsServObj.Tables("ServObj")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            .GSel1.gInsert.Enabled = permitted("ServObj", "Insert")
            .GSel1.gEdit.Enabled = permitted("ServObj", "Update")
            .GSel1.gDelete.Enabled = permitted("ServObj", "Delete")
            soEnabler(False)
            inedit = 0
        End With 'oServObj

    End Sub 'ActionOng1Cancel_Click

    Friend Sub ActionOn_Gsel1_Edit_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            InEditOrInsert = True
            If .GSel1.gEdit.Text = "Edit" Then
                dsServObj.Tables("ServObj").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
                soEnabler(True)
                .GSel1.DataGrid.ReadOnly = False
                .GSel1.DataGrid.AllowNavigation = False
                .GSel1.DataGrid.Enabled = True
                .GSel2.DataGrid.Enabled = False
                .GSel1.gDelete.Visible = False
                .GSel1.gInsert.Visible = False
                .GSel1.gEdit.Visible = False
                .GSel1.gOK.Visible = True
                .GSel1.gCancel.Visible = True
                inedit = 1
            ElseIf .GSel2.gEdit.Text = "Revise" Then
                ' wasdex = old = revised
                ' holddex = new = superseded
                Dim wasdex, holddex As Integer
                wasdex = .GSel1.DataGrid.CurrentRowIndex
                Dim HoldRow(0, dsServObj.Tables(0).Columns.Count - 1)
                Dim holdcol As Integer
                For holdcol = 0 To dsServObj.Tables(0).Columns.Count - 1
                    HoldRow(0, holdcol) = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(holdcol)
                Next
                .BindingContext(dsServObj.Tables("ServObj")).EndCurrentEdit()
                .BindingContext(dsServObj.Tables("ServObj")).Position = .BindingContext(dsServObj.Tables("ServObj")).Count - 1
                .BindingContext(dsServObj.Tables("ServObj")).AddNew()
                .BindingContext(dsServObj.Tables("ServObj")).Position = .BindingContext(dsServObj.Tables("ServObj")).Count - 1
                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsServObj.Tables("ServObj")).Count - 1
                holddex = .GSel1.DataGrid.CurrentRowIndex
                For holdcol = 0 To dsServObj.Tables(0).Columns.Count - 1
                    If holdcol = 23 Then
                        dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(holdcol) = ""
                    ElseIf holdcol = 24 Then
                        dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(holdcol) = #1/1/1900#
                    Else
                        dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(holdcol) = HoldRow(0, holdcol)
                    End If
                Next
                If "" = dsServObj.Tables(0).Rows(wasdex)(3).trim Then 'trim(.dataray[wasdex,4])
                    dsServObj.Tables(0).Rows(wasdex)(3) = "Original - Superseded"
                Else
                    If dsServObj.Tables(0).Rows(wasdex)(3).indexof("Original") >= 0 Then '$.dataray[wasdex,4]
                        dsServObj.Tables(0).Rows(wasdex)(3) = "Original - Superseded"
                    Else
                        If dsServObj.Tables(0).Rows(wasdex)(3).indexof("Revision") >= 0 Then '$.dataray[wasdex,4]
                            dsServObj.Tables(0).Rows(wasdex)(3) = "Revision - Superseded"
                        End If
                    End If
                End If
                If "" = dsServObj.Tables(0).Rows(holddex)(3).trim Then 'trim(.dataray[holddex,4])
                    dsServObj.Tables(0).Rows(holddex)(3) = "Revision - Completed"
                Else
                    If dsServObj.Tables(0).Rows(holddex)(3).indexof("Completed") >= 0 Then '$.dataray[holddex,4]
                        dsServObj.Tables(0).Rows(holddex)(3) = "Revision - Completed"
                    Else
                        If dsServObj.Tables(0).Rows(holddex)(3).indexof("Signed") >= 0 Then '$.dataray[holddex,4]
                            dsServObj.Tables(0).Rows(holddex)(3) = "Revision - Signed"
                        End If
                    End If
                End If
                dsServObj.Tables("ServObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(dsServObj.Tables("Servobj").Columns.Count - 1) = GetaKey("ServObj")
                dsServObj.Tables("ServObj").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
                soEnabler(True)
                .GSel1.DataGrid.ReadOnly = False
                .GSel1.DataGrid.AllowNavigation = False
                .GSel1.DataGrid.Enabled = True
                .GSel2.DataGrid.Enabled = False
                .GSel1.DataGrid.Enabled = True
                .GSel2.DataGrid.Enabled = False
                .GSel1.gDelete.Visible = False
                .GSel1.gInsert.Visible = False
                .GSel1.gEdit.Visible = False
                .GSel1.gOK.Visible = True
                .GSel1.gCancel.Visible = True
                inedit = 1
            End If
        End With 'oServObj
    End Sub 'ActionOng1Edit_Click 

    Friend Sub ActionOn_Gsel1_Delete_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            InEditOrInsert = False
            Dim z As Integer = 0
            If dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3).indexof("Revision") >= 0 Then
                Dim foundprev As Boolean = False
                Dim foundexecuted As Date = #1/1/1900#
                Dim foundkey As Integer = 0
                Dim prevdex As Integer = 0
                Dim i As Integer
                For i = 1 To dsServObj.Tables(0).Rows.Count - 1 'alen(.dataray, 1)
                    If i <> .GSel1.DataGrid.CurrentRowIndex Then '.list.listindex Then
                        If dsServObj.Tables(0).Rows(i)(0) = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(0) Then '.dataray[i,1]==.dataray[.list.listindex,1]
                            If dsServObj.Tables(0).Rows(i)(4) > foundexecuted Then 'ctot(.dataray[i,5])>foundexecuted
                                foundexecuted = dsServObj.Tables(0).Rows(i)(4) 'ctot(.dataray[i,5])
                                foundkey = dsServObj.Tables(0).Rows(i)(dsServObj.Tables(0).Columns.Count - 1) '.dataray[i,alen(.dataray,2)]
                                prevdex = i
                            End If
                        End If
                    End If
                Next
                Dim newstate As String = ""
                If dsServObj.Tables(0).Rows(prevdex)(3).indexof("Revision") >= 0 Then '$.dataray[prevdex,4]
                    newstate = "Revision"
                Else
                    newstate = "Original"
                End If
                If "" <> dsServObj.Tables(0).Rows(prevdex)(22).trim Then '(.dataray[prevdex,23])
                    newstate = newstate + " - Signed"
                Else
                    If dsServObj.Tables(0).Rows(prevdex)(7) > #1/1/1900# Then 'ctod(thisform.pageFRAME1.page1.gsel1.dataray[prevdex,8])>ctod('01/01/1900')
                        newstate = newstate + " - Completed"
                    End If
                End If
                dsServObj.Tables(0).Rows(prevdex)(3) = newstate '.dataray[prevdex,4]=newstate
                'tranmodi="UPDATE SERVOBJ SET SO_STATE = '"+newstate+"' WHERE SERVOBJ_KEY = "+ltrim(str(.dataray[prevdex,alen(.dataray,2)]))
                'thisform.deferredupdatecount = thisform.deferredupdatecount + 1
                'dimension thisform.deferredupdates[thisform.deferredupdatecount]
                'thisform.deferredupdates[thisform.deferredupdatecount]=tranmodi
                If dsTimeSlip.Tables(0).Rows.Count > 0 Then
                    For z = 0 To dsTimeSlip.Tables(0).Rows.Count - 1
                        'dsTimeSlip.Tables(0).Rows(z)(9) = dsServObj.Tables(0).Rows(prevdex)(26)
                        dsTimeSlip.Tables(0).Rows(z)(dsTimeSlip.Tables(0).Columns.Count - 1) = dsServObj.Tables(0).Rows(prevdex)(dsServObj.Tables(0).Columns.Count - 1)
                    Next
                    dsTimeSlip.Tables("TimeSlip").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                    daTimeSlip.Update(dsTimeSlip.Tables("TimeSlip"))
                End If
                'tranmodi="UPDATE TODOLISTTIMESLIP SET SERVOBJ_KEY = '"+ltrim(str(.dataray[prevdex,alen(.dataray,2)]))+"' WHERE servobj_key ="+ltrim(str(.dataray[.list.listindex,alen(.dataray,2)]))
                'thisform.deferredupdatecount = thisform.deferredupdatecount + 1
                'dimension thisform.deferredupdates[thisform.deferredupdatecount]
                'thisform.deferredupdates[thisform.deferredupdatecount]=tranmodi
            Else
                'tranmodi="DELETE TODOLISTTIMESLIP WHERE servobj_key ="+ltrim(str(.dataray[.list.listindex,alen(.dataray,2)]))
                'thisform.deferredupdatecount = thisform.deferredupdatecount + 1
                'dimension thisform.deferredupdates[thisform.deferredupdatecount]
                'thisform.deferredupdates[thisform.deferredupdatecount]=tranmodi
                If dsTimeSlip.Tables(0).Rows.Count > 0 Then
                    For z = 0 To dsTimeSlip.Tables(0).Rows.Count - 1
                        .BindingContext(dsTimeSlip.Tables(0)).RemoveAt(z)
                    Next
                    dsTimeSlip.Tables("TimeSlip").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                    daTimeSlip.Update(dsTimeSlip.Tables("TimeSlip"))
                End If
            End If
            .BindingContext(dsServObj.Tables("ServObj")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            dsServObj.Tables("ServObj").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daServObj.Update(dsServObj.Tables("ServObj"))
        End With 'oServObj
    End Sub 'ActionOng1Delete_Click

    Friend Sub ActionOn_Gsel2_Insert_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            InEditOrInsert = True
            inedit = 0
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
            Try
                .BindingContext(dsTimeSlip.Tables("TimeSlip")).EndCurrentEdit()
                .BindingContext(dsTimeSlip.Tables("TimeSlip")).Position = .BindingContext(dsTimeSlip.Tables("TimeSlip")).Count - 1
                .BindingContext(dsTimeSlip.Tables("TimeSlip")).AddNew()
                .BindingContext(dsTimeSlip.Tables("TimeSlip")).Position = .BindingContext(dsTimeSlip.Tables("TimeSlip")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsTimeSlip.Tables(0)).Position
                dsTimeSlip.Tables(0).Rows(NewRowDex)(0) = Now ' 0. actiondate,
                dsTimeSlip.Tables(0).Rows(NewRowDex)(1) = "" ' 1. ts_status, 
                dsTimeSlip.Tables(0).Rows(NewRowDex)(2) = Now ' 2. timein, 
                dsTimeSlip.Tables(0).Rows(NewRowDex)(3) = Now ' 3. timeout, 
                dsTimeSlip.Tables(0).Rows(NewRowDex)(4) = 0 ' 4. units, 
                dsTimeSlip.Tables(0).Rows(NewRowDex)(5) = "" ' 5. notes, 
                dsTimeSlip.Tables(0).Rows(NewRowDex)(6) = "" ' 6. signature, 
                dsTimeSlip.Tables(0).Rows(NewRowDex)(7) = Now ' 7. coversthru, 
                dsTimeSlip.Tables(0).Rows(NewRowDex)(8) = #1/1/1900#   ' 8. signoffdate, 
                dsTimeSlip.Tables(0).Rows(NewRowDex)(9) = dsServObj.Tables("ServObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(26)  ' 9. servobj_key, 
                dsTimeSlip.Tables(0).Rows(NewRowDex)(10) = userlast.Trim + "," + userfirst.Trim + " " + usermiddle.Trim '10. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as writer, 
                dsTimeSlip.Tables(0).Rows(NewRowDex)(11) = userstafky  '11. resp_key, 
                dsTimeSlip.Tables(0).Rows(NewRowDex)(12) = -1  '12. timeslip_key 

                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsTimeSlip.Tables("TimeSlip")).Count - 1
                .GSel2.DataGrid.Refresh()
                .Refresh()
                dsTimeSlip.Tables("TimeSlip").Rows(.GSel2.DataGrid.CurrentRowIndex)(12) = GetaKey("ToDoListTimeslip")
            Catch ex As Exception

            End Try
            tsEnabler(True)
            .GSel2.gDelete.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oServObj
    End Sub 'ActionOng2Insert_Click 

    Friend Sub ActionOn_Gsel2_OK_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            InEditOrInsert = False
            If "" <> dsTimeSlip.Tables("TimeSlip").Rows(.GSel2.DataGrid.CurrentRowIndex)(0).trim _
            And "" <> dsTimeSlip.Tables("TimeSlip").Rows(.GSel2.DataGrid.CurrentRowIndex)(1).trim Then
                If mblocksign Then
                    NotesToSignCount = NotesToSignCount + 1
                    'Dim holdnotesray(notestosignray.GetUpperBound(0), 2)
                    'Dim mojo As Integer
                    'For mojo = 0 To notestosignray.GetUpperBound(0)
                    '    holdnotesray(mojo, 0) = notestosignray(mojo, 0)
                    '    holdnotesray(mojo, 1) = notestosignray(mojo, 1)
                    '    holdnotesray(mojo, 2) = notestosignray(mojo, 1)
                    'Next
                    ReDim Preserve NotesToSignRay(NotesToSignCount)
                    'For mojo = 0 To holdnotesray.GetUpperBound(0)
                    '    notestosignray(mojo, 0) = holdnotesray(mojo, 0)
                    '    notestosignray(mojo, 1) = holdnotesray(mojo, 1)
                    '    notestosignray(mojo, 1) = holdnotesray(mojo, 2)
                    'Next
                    NotesToSignRay(NotesToSignRay.GetUpperBound(0)).title = dsServObj.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1)
                    NotesToSignRay(NotesToSignRay.GetUpperBound(0)).notes = dsServObj.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(5)
                    NotesToSignRay(NotesToSignRay.GetUpperBound(0)).type = "TIMESLIP"
                Else
                    Dim TimeSlipSignForm As TimeSlipSign
                    TimeSlipSignForm.ShowDialog()
                End If
                If "" = dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).trim Then 'TRIM(.dataray[.list.listindex,2])
                    dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1) = "Original"
                End If
                If #1/1/1900# = dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(8) Then   '.dataray[.list.listindex,9]
                    dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(6) = Now
                End If
                If "" <> dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(6).trim Then '.dataray[.list.listindex,7]
                    If dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).indexof("Draft") >= 0 Then '$.dataray[.list.listindex,2]
                        dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1) = dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).replace("Draft", "Signed") '.dataray[.list.listindex,2]=strtran(.dataray[.list.listindex,2],"Draft","Signed")
                    Else
                        dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).trim = dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).trim + " - Signed" '.dataray[.list.listindex,2]=.dataray[.list.listindex,2]+" - Signed"
                    End If
                Else
                    If dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).indexof("Draft") < 0 Then 'not  "Draft"$.dataray[.list.listindex,2]
                        dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).trim = dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).trim + " - Draft" '.dataray[.list.listindex,2]=.dataray[.list.listindex,2]+" - Draft"
                    End If
                End If
                dsTimeSlip.Tables("TimeSlip").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                daTimeSlip.Update(dsTimeSlip.Tables("TimeSlip"))
                .GSel2.gInsert.Text = "Insert"
                tsEnabler(False)
                If dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).indexof("Signed") >= 0 Then
                    .GSel2.gEdit.Text = "Revise"
                    .GSel2.gDelete.Enabled = UserIsSysAdmin
                    .p2Label5.Text = "Signed By"
                Else
                    .GSel2.gEdit.Text = "Edit"
                    .GSel2.gDelete.Enabled = permitted("ToDoListTimeSlip", "Delete")
                    .p2Label5.Text = "Written By"
                End If
                .GSel2.gDelete.Visible = True
                .GSel2.gInsert.Visible = True
                .GSel2.gEdit.Visible = True
                .GSel2.gInsert.Enabled = permitted("ToDoListTimeSlip", "Insert")
                .GSel2.gEdit.Enabled = permitted("ToDoListTimeSlip", "Update")
                .GSel2.gOK.Visible = False
                .GSel2.gCancel.Visible = False
                inedit = 1
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("The Service Objective number and Title fields must be filled out" + Chr(13) + "in order to insert this record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel2_Cancel_Click(sender, e)
                End If
            End If
        End With 'oServObj
    End Sub 'ActionOng2OK_Click 

    Friend Sub ActionOn_Gsel2_Cancel_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            InEditOrInsert = False
            .BindingContext(dsTimeSlip.Tables("TimeSlip")).CancelCurrentEdit()
            dsTimeSlip.Tables("TimeSlip").Rows(.GSel2.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsTimeSlip.Tables("TimeSlip").Rows(.GSel2.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsTimeSlip.Tables("TimeSlip")).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            soEnabler(False)
            .GSel2.gDelete.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gInsert.Enabled = permitted("ToDoListTimeSlip", "Insert")
            .GSel2.gEdit.Enabled = permitted("ToDoListTimeSlip", "Update")
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
            inedit = 0
        End With 'oServObj
    End Sub 'ActionOng2Cancel_Click 

    Friend Sub ActionOn_Gsel2_Edit_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            InEditOrInsert = True
            If .GSel2.gEdit.Text = "Edit" Then
                dsTimeSlip.Tables("TimeSlip").Rows(.GSel2.DataGrid.CurrentRowIndex).BeginEdit()
                soEnabler(True)
                .GSel2.DataGrid.ReadOnly = False
                .GSel2.DataGrid.AllowNavigation = False
                .GSel2.DataGrid.Enabled = True
                .GSel2.gDelete.Visible = False
                .GSel2.gInsert.Visible = False
                .GSel2.gEdit.Visible = False
                .GSel2.gOK.Visible = True
                .GSel2.gCancel.Visible = True
                inedit = 1
            ElseIf .GSel2.gEdit.Text = "Revise" Then
                ' wasdex = old = revised
                ' holddex = new = superseded
                Dim wasdex, holddex As Integer
                wasdex = .GSel1.DataGrid.CurrentRowIndex
                Dim HoldRow(0, dsTimeSlip.Tables(0).Columns.Count - 1)
                Dim holdcol As Integer
                For holdcol = 0 To dsTimeSlip.Tables(0).Columns.Count - 1
                    HoldRow(0, holdcol) = dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(holdcol)
                Next
                .BindingContext(dsTimeSlip.Tables("TimeSlip")).EndCurrentEdit()
                .BindingContext(dsTimeSlip.Tables("TimeSlip")).Position = .BindingContext(dsTimeSlip.Tables("TimeSlip")).Count - 1
                .BindingContext(dsTimeSlip.Tables("TimeSlip")).AddNew()
                .BindingContext(dsTimeSlip.Tables("TimeSlip")).Position = .BindingContext(dsTimeSlip.Tables("TimeSlip")).Count - 1
                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsTimeSlip.Tables("TimeSlip")).Count - 1
                holddex = .GSel2.DataGrid.CurrentRowIndex
                For holdcol = 0 To dsTimeSlip.Tables(0).Columns.Count - 1
                    If holdcol = 0 Then
                        dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(holdcol) = Now
                    ElseIf holdcol = 1 Then
                        dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(holdcol) = "Revision - Draft"
                    ElseIf holdcol = 6 Then
                        dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(holdcol) = ""
                    ElseIf holdcol = 8 Then
                        dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(holdcol) = ""
                    Else
                        dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(holdcol) = HoldRow(0, holdcol)
                    End If
                Next
                dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(dsTimeSlip.Tables(0).Columns.Count - 1) = GetaKey("TODOLISTTIMESLIP")
                'With this.parent
                '.dataray[holddex,alen(.dataray,2)]= getakey(this.parent.tablename)
                'With .parent
                .p2Label6.Text = "Revised Date"
                .p2Label5.Text = "Revised By"
                '.stillinserting=true
                soEnabler(True)
                .GSel2.DataGrid.ReadOnly = False
                .GSel2.DataGrid.AllowNavigation = False
                .GSel2.DataGrid.Enabled = True
                .GSel2.gDelete.Visible = False
                .GSel2.gInsert.Visible = False
                .GSel2.gEdit.Visible = False
                .GSel2.gOK.Visible = True
                .GSel2.gCancel.Visible = True
                inedit = 1
            End If
        End With 'oServObj
    End Sub 'ActionOng2Edit_Click 

    Friend Sub ActionOn_Gsel2_Delete_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        InEditOrInsert = False
        oServObj.BindingContext(dsTimeSlip.Tables("TimeSlip")).RemoveAt(oServObj.GSel2.DataGrid.CurrentRowIndex)
        dsTimeSlip.Tables("TimeSlip").Rows(oServObj.GSel2.DataGrid.CurrentRowIndex).EndEdit()
        daTimeSlip.Update(dsTimeSlip.Tables("TimeSlip"))

    End Sub 'ActionOng2Delete_Click

    Friend Sub ActionOn_soText1_TextChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        'If glcustom_calif Then
        '   do form traindex with this,true
        '   this.Parent.text2.setFocus()
        'endif

    End Sub 'ActionOnsoText1_TextChanged 

    Friend Sub ActionDisableSpellChkr _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        oServObj.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr 
    Friend Sub ActionOn_soStart_Validating _
            (ByVal sender As Object, _
             ByVal e As System.ComponentModel.CancelEventArgs)

        With oServObj
            Dim retval As Boolean = True
            If .soStart.Value >= admit And .soStart.Value <= DateAdd(DateInterval.Year, 20, Now) Then '   date()+20*365.2425
                retval = True
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("This date cannot be before " + openfirst + "'s admitted date or more than 20 years in the future." + Chr(13) + "Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel, "Invalid Date")
                If usersaid = MsgBoxResult.Cancel Then
                    ActionOn_Gsel1_Edit_Click(sender, e)
                Else
                    retval = False
                End If
            End If
            If Not retval Then
                .soStart.Invalidate()
            End If
        End With 'oServObj
    End Sub 'ActionOnsoStart_Validating 

    Friend Sub ActionOn_soTarget_ValueChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            Dim retval As Boolean = True
            If .soTarget.Value >= .soStart.Value And .soTarget.Value <= DateAdd(DateInterval.Year, 20, Now) Then '   date()+20*365.2425
                retval = True
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("This date cannot be before the start date or more than 20 years in the future." + Chr(13) + "Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel, "Invalid Date")
                If usersaid = MsgBoxResult.Cancel Then
                    ActionOn_Gsel1_Edit_Click(sender, e)
                Else
                    retval = False
                End If
            End If
            If Not retval Then
                .soTarget.Invalidate()
            End If
        End With 'oServObj
    End Sub 'ActionOnsoTarget_ValueChanged 

    Friend Sub ActionOn_soCompleted_Validating _
            (ByVal sender As Object, _
             ByVal e As System.ComponentModel.CancelEventArgs)

        'if ctod(this.value)>=ctod(thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,6]) and  ctod(this.value)<=date() 
        Dim retval As Boolean = False
        With oServObj
            If .soCompleted.Value >= dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(5) And .soCompleted.Value <= Now Then
                retval = True
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("This date must be between " + dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(5).ToString.Trim + " and today." + Chr(13) + "Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel, "Invalid Date")
                If usersaid = MsgBoxResult.Cancel Then
                    ActionOn_Gsel1_Edit_Click(sender, e)
                Else
                    retval = 0
                End If
            End If
            If Not retval Then
                .soCompleted.Invalidate()
            End If
        End With 'oServObj
    End Sub 'ActionOnsoCompleted_Validating 

    Friend Sub ActionOn_soResponsible_SelectedIndexChanged _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        If InEditOrInsert Then
            With oServObj
                Dim zed As Integer
                For zed = 0 To allStaff.GetUpperBound(0)
                    If .soResponsible.Items(.soResponsible.SelectedIndex) = allStaff(zed).StaffName Then
                        dsServObj.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(16) = allStaff(zed).StaffKey
                        Exit For
                    End If
                Next
            End With 'oServObj
        End If
    End Sub 'ActionOnsoResponsible_SelectedIndexChanged

    Friend Sub ActionOn_soNotes_KeyPress _
            (ByVal sender As Object, _
             ByVal e As System.Windows.Forms.KeyPressEventArgs)

        'LPARAMETERS(nKeyCode, nShiftAltCtrl)
        If e.KeyChar = Microsoft.VisualBasic.ChrW(118) Then 'nkeycode = -6 Then
            'do getconn
            Dim daStuff As New OdbcDataAdapter
            Dim dsStuff As New DataSet
            Dim StuffCmd As New OdbcCommand
            Dim StuffConn As New OdbcConnection(strconn)
            getconn()
            Dim tq As String = ""
            tq = "Select top 1 notes from servobj where client_key=" + _
                 openclikey.ToString.Trim + _
                 " and objno='" + _
                 oServObj.soText1.Text.Trim + _
                 "' and target<'" + _
                 oServObj.soTarget.Value.ToString.Trim + _
                 "' and completed>'01/01/1900'"
            Try
                StuffCmd.CommandText = tq
                daStuff.SelectCommand = StuffCmd
                daStuff.Fill(dsStuff, "ServObjNotes")
            Catch ex As Exception
                MsgBox("Error: Unable to access ServObj table " & ex.Message & ": " & ex.Source, _
                        MsgBoxStyle.OkOnly, _
                        "Select ServObj")
            End Try
            If dsStuff.Tables("ServObjNotes").Rows.Count > 0 Then
                oServObj.soNotes.Text = dsStuff.Tables("ServObjNotes").Rows(0)(0)
            End If
            'If not oOldNotes.eof Then
            '    this.Value = Trim(this.Value) + oOldNotes.Fields("NOTES").value
            '    this.SelStart = Len(this.Value)
            '    this.refresh()
            'End If
            dsStuff.Clear()
            dsStuff.Dispose()
            dsStuff = Nothing
            daStuff.Dispose()
            daStuff = Nothing
            dropconn(StuffConn)
        End If
    End Sub 'ActionOnsoNotes_KeyPress 

    Friend Sub ActionOn_soCoversFrom_Validating _
            (ByVal sender As Object, _
             ByVal e As System.ComponentModel.CancelEventArgs)

        With oServObj
            Dim beforedate As Date
            Dim retval As Boolean = False
            beforedate = DateAdd(DateInterval.Day, -365, dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(5)) ')ctod(thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,6])-365.2425
            'if ctod(this.value)>=beforedate and  ctod(this.value)<=ctod(thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,6])+1 and  (ctod(this.value)<ctod(thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,10]) or  ""=thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,10])
            If .soCoversFrom.Value >= beforedate And _
               .soCoversFrom.Value <= DateAdd(DateInterval.Day, 1, dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(5)) And _
               .soCoversFrom.Value < dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(9) Or _
               #1/1/1900# = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(9) Then
                retval = True
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox( _
                                  "This date must be between " + _
                                       beforedate.ToString.Trim + _
                                       "and " + _
                                       .soStart.ToString.Trim + _
                                       "." + _
                                       Chr(13) + _
                                       "Click OK to try again.  Click Cancel to abandon.", _
                                  MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel, _
                                  "Invalid Date" _
                                 )
                If usersaid = MsgBoxResult.Cancel Then
                    ActionOn_Gsel1_Edit_Click(sender, e)
                Else
                    retval = False
                End If
            End If
            If Not retval Then
                .soCoversFrom.Invalidate()
            End If
        End With 'SerObjForm
    End Sub 'ActionOnsoCoversFrom_Validating 
    Friend Sub ActionOn_soCoversThru_Validating _
            (ByVal sender As Object, _
             ByVal e As System.ComponentModel.CancelEventArgs)

        Dim AfterDate As Date = #1/1/1900#
        Dim Retval As Boolean = False
        Dim UserSaid As MsgBoxResult
        Dim StartTargWindow As Date = #1/1/1900#
        Dim cMsg As String = ""

        With oServObj
            AfterDate = DateAdd(DateInterval.Day, 365, dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(5)) 'ctod(thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,6])+365.2425
            'if (ctod(this.value)>=ctod(thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,9]) and  ctod(this.value)<=afterdate) or  (""=thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,9] and  ""=thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,10])
            If (.soCoversThru.Value >= dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(8) And _
                .soCoversThru.Value <= AfterDate) Or _
               (#1/1/1900# = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(8) And _
                #1/1/1900# = dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(9)) Then
                Retval = True
                'if ctod(this.value)>=ctod(thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,6])
                If .soCoversThru.Value >= dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(5) Then
                    'startargwindow=(ctod(thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,7])-ctod(thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,6]))+1
                    StartTargWindow = DateAdd(DateInterval.Day, _
                                              1, _
                                              dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(6) - _
                                               dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(5))

                    'thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,6]=dtoc(ctod(this.Value)+1)
                    dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(5) = DateAdd(DateInterval.Day, _
                                                                                      1, _
                                                                                      .soCoversThru.Value)

                    'thisform.pageframe1.page1.gsel1.dataray[thisform.pageframe1.page1.gsel1.list.listindex,7]=dtoc(ctod(this.Value)+startargwindow)
                    dsServObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(6) = .soCoversThru.Value + StartTargWindow
                    cMsg = "The Start Date for this objective was found to be within the Covers - Through window." + _
                           "  The Start and Target dates have been adjusted to be immediately after the Covers - Through window." + _
                           "  Click OK to accept these values or click Cancel to abandon."

                    UserSaid = MsgBox(cMsg, _
                                      MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel, _
                                      "Invalid Date")
                    If UserSaid = MsgBoxResult.Cancel Then
                        ActionOn_Gsel1_Edit_Click(sender, e)
                    Else
                        Retval = True
                    End If
                End If
            Else
                cMsg = "This date must be between " + _
                       .soCoversFrom.Value.ToString.Trim + _
                       " and " + _
                       .soStart.ToString.Trim + _
                       "." + _
                       Chr(13) + _
                       "Click OK to try again.  Click Cancel to abandon."
                UserSaid = MsgBox(cMsg, _
                                  MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel, _
                                  "Invalid Date")
                If UserSaid = MsgBoxResult.Cancel Then
                    ActionOn_Gsel1_Edit_Click(sender, e)
                Else
                    Retval = False
                End If
            End If
            If Not Retval Then
                .soCoversThru.Invalidate()
            End If
        End With 'oServObj
    End Sub 'ActionOnsoCoversThru_Validating 

    Friend Sub ActionOn_Gsel2_DataGrid_CurrentCellChanged _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        With oServObj
            If dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).indexof("Signed") > 0 Then '"Signed"$.gsel1.dataray[.gsel1.list.listindex,2]
                .p2Label5.Text = "Signed By"
                .GSel2.gEdit.Text = "Revise"
                .GSel2.gDelete.Enabled = UserIsSysAdmin
                If dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).indexof("Revi") >= 0 Then
                    .p2Label9.Visible = True
                    .DateTimePicker5.Visible = True
                Else
                    .p2Label9.Visible = False
                    .DateTimePicker5.Visible = False
                End If
            Else
                If dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).indexof("Revi") > 0 Then '"Revi"$.gsel1.dataray[.gsel1.list.listindex,2]
                    .p2Label5.Text = "Revised By"
                    .GSel2.gEdit.Text = "Edit"
                    .GSel2.gDelete.Enabled = True
                    .p2Label9.Visible = True
                    .DateTimePicker5.Visible = True
                Else
                    .p2Label5.Text = "Written By"
                    .GSel2.gEdit.Text = "Edit"
                    .GSel2.gDelete.Enabled = True
                    .p2Label9.Visible = False
                    .DateTimePicker5.Visible = False
                End If
            End If
            .GSel2.gInsert.Enabled = True
            .GSel2.gEdit.Enabled = True

            Dim z As Integer
            For z = 0 To UnitTypeRay.GetUpperBound(0)
                If dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(17) = UnitTypeRay(z).Substring(0, 1) Then
                    .p2Combo1.SelectedIndex = z
                    Exit For
                Else
                    .p2Combo1.SelectedIndex = 0
                End If
            Next
            If dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(17) = "D" _
            Or dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(17) = "U" _
            Or dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(17) = "H" Then
                .p2Label1.Visible = True
                .p2Label2.Visible = True
                .tsTimeIn.Visible = True
                .tsTimeOut.Visible = True
            Else
                .p2Label1.Visible = False
                .p2Label2.Visible = False
                .tsTimeIn.Visible = False
                .tsTimeOut.Visible = False
            End If
            'if dtos(ctod(thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),22]))>"19000101"
            If dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(21) > #1/1/1900# Then
                .DateTimePicker6.Value = dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(21)
            Else
                .DateTimePicker6.Value = #1/1/1900# '  /  /  '
            End If
            .p2Check3.Checked = False
            If dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(26) > 0 Then
                .p2Check2.Visible = True
                .p2Check2.Checked = dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(20) > 0 '&& True
                .p2Label11.Visible = .p2Check2.Checked
                .p2Label13.Visible = .p2Check2.Checked
                .p2Label14.Visible = .p2Check2.Checked
                .p2Label15.Visible = .p2Check2.Checked
                .p2Label16.Visible = .p2Check2.Checked
                .p2Combo4.Visible = .p2Check2.Checked
                .p2Combo5.Visible = .p2Check2.Checked
                .p2Text7.Visible = .p2Check2.Checked
                .HTextBox6.Visible = .p2Check2.Checked
                .p2Text6.Visible = .p2Check2.Checked
                .p2Label17.Visible = .p2Check2.Checked
                .DateTimePicker6.Visible = .p2Check2.Checked
                .p2Check3.Visible = .p2Check2.Checked
                .Modi_Label.Visible = .p2Check2.Checked
                .p2Modi2.Visible = .p2Check2.Checked
                If .p2Check2.Checked Then
                    Dim ProcFound As Boolean = False
                    For z = 0 To ProductCodes.GetUpperBound(0)
                        If dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(23) = ProductCodes(z).ProcID Then
                            .p2Combo4.SelectedIndex = z
                            '.combo4.refresh()
                            '.text7.refresh()
                            '.text8.refresh()
                            '.text6.refresh()
                            '.modi1.refresh()
                            ProcFound = True
                            Exit For
                        End If
                    Next
                    If Not ProcFound Then
                        .p2Combo4.SelectedIndex = -1
                        '.combo4.refresh()
                        '.text7.refresh()
                        '.text8.refresh()
                        '.text6.refresh()
                        '.modi1.refresh()
                    End If
                End If
            Else
                .p2Check2.Visible = False
                .p2Label11.Visible = False
                .p2Label13.Visible = False
                .p2Label14.Visible = False
                .p2Label15.Visible = False
                .p2Label16.Visible = False
                .p2Combo4.Visible = False
                .p2Combo5.Visible = False
                .p2Text7.Visible = False
                .HTextBox6.Visible = False
                .p2Text6.Visible = False
                .p2Label17.Visible = False
                .DateTimePicker6.Visible = False
                .p2Check3.Visible = False
                .Modi_Label.Visible = False
                .p2Modi2.Visible = False
            End If

        End With 'oServObj
    End Sub 'ActionOnDataGrid2_CurrentCellChanged 

    Friend Sub ActionOn_tsTimeOut_LostFocus _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        'Me.tsUnits.Value = floor(((ctot(.timeout.value) - ctot(.timein.Value)) / 60) / 15)
        Dim start, endd As Integer

        With oServObj
            start = (DatePart(DateInterval.Hour, .tsTimeIn.Value) * 60) + _
                     DatePart(DateInterval.Minute, .tsTimeIn.Value)

            endd = (DatePart(DateInterval.Hour, .tsTimeOut.Value) * 60) + _
                    DatePart(DateInterval.Minute, .tsTimeOut.Value)

            .tsUnits.Value = Math.Floor((endd - start) / 15)
            '.gsel1.dataray[.gsel1.list.ListIndex,5]=floor(((ctot(.timeout.value)-ctot(.timein.Value))/60)/15)
        End With 'oServObj

    End Sub 'ActionOntsTimeOut_LostFocus 

    Friend Sub ActionOn_tsNoteDate_Validating _
            (ByVal sender As Object, _
             ByVal e As System.ComponentModel.CancelEventArgs)

        Dim usersaid As MsgBoxResult
        Dim retval As Boolean = False
        Dim cMsg As String = ""

        With oServObj
            If .tsNoteDate.Value > Now Then
                cMsg = "Time Slip notes cannot be future dated!" + _
                       Chr(13) + _
                       "Click OK to enter the date again or click Cancel to abandon."

                usersaid = MsgBox(cMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel, "Invalid Time")
                If usersaid = MsgBoxResult.Cancel Then
                    ActionOn_Gsel2_Edit_Click(sender, e)
                Else
                    retval = False
                End If
            Else
                If .tsNoteDate.Value >= dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(5) And _
                   .tsNoteDate.Value <= Now Then
                    retval = True
                Else
                    cMsg = "This date cannot be before the start date of this objective or in the future." + _
                           Chr(13) + _
                           "Click OK to try again.  Click Cancel to abandon."

                    usersaid = MsgBox(cMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel, "Invalid Time")
                    If usersaid = MsgBoxResult.Cancel Then
                        ActionOn_Gsel2_Edit_Click(sender, e)
                    Else
                        retval = False
                    End If
                End If
            End If
            If Not retval Then
                .tsNoteDate.Invalidate()
            End If
        End With 'oServObj
    End Sub 'ActionOntsNoteDate_Validating 

    Friend Sub ActionOn_tsCoversThrough_Validating _
            (ByVal sender As Object, _
             ByVal e As System.ComponentModel.CancelEventArgs)

        Dim usersaid As MsgBoxResult
        Dim retval As Boolean = False
        Dim cMsg As String = ""

        With oServObj
            If .tsCoversThrough.Value > Now Then
                cMsg = "Time Slip notes cannot cover a future date!" + _
                       Chr(13) + _
                       "Click OK to enter the date again or click Cancel to abandon."

                usersaid = MsgBox(cMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel, "Invalid Time")
                If usersaid = MsgBoxResult.Cancel Then
                    ActionOn_Gsel2_Edit_Click(sender, e)
                Else
                    retval = False
                End If
            Else
                If .tsCoversThrough.Value >= dsTimeSlip.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(5) And _
                   .tsCoversThrough.Value <= Now Then
                    retval = True
                Else
                    cMsg = "This date cannot be before the start date of this objective or in the future." + _
                           Chr(13) + _
                           "Click OK to try again.  Click Cancel to abandon."

                    usersaid = MsgBox(cMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel, "Invalid Time")
                    If usersaid = MsgBoxResult.Cancel Then
                        ActionOn_Gsel2_Edit_Click(sender, e)
                    Else
                        retval = False
                    End If
                End If
            End If
            If Not retval Then
                .tsCoversThrough.Invalidate()
            End If
        End With 'oServObj
    End Sub 'ActionOntsCoversThrough_Validating 

    Friend Sub ActionOn_soText2_GotFocus _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        With oServObj
            TextToCheck = .soText2.Text
            ControlBeingChecked = .soText2
            .btnSpellChkr.Enabled = True
        End With 'oServObj
    End Sub 'ActionOnsoText2_GotFocus

    Friend Sub ActionOn_soInstructions_GotFocus _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        With oServObj
            TextToCheck = .soInstructions.Text
            ControlBeingChecked = .soInstructions
            .btnSpellChkr.Enabled = True
        End With 'oServObj
    End Sub

    Friend Sub ActionOn_soNotes_GotFocus _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        With oServObj
            TextToCheck = .soNotes.Text
            ControlBeingChecked = .soNotes
            .btnSpellChkr.Enabled = True
        End With 'oServObj
    End Sub

    Friend Sub ActionOn_tsNotes_GotFocus _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        With oServObj
            TextToCheck = .tsNotes.Text
            ControlBeingChecked = .tsNotes
            .btnSpellChkr.Enabled = True
        End With 'oServObj
    End Sub

    Friend Sub ActionOn_TabPage3_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)


        GetTimeSlipBalance()
        With oServObj
            If Not .title_Text.Enabled Then
                'if me.pageframe1.page1.gsel1.dataray[max(1,me.pageframe1.page1.gsel1.list.ListIndex),27]=0
                If dsServObj.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(dsServObj.Tables(0).Columns.Count - 1) = 0 Then
                    .p3_Label10.Visible = False
                    .p3Check1.Visible = True
                    .p3Check1.Enabled = True
                    .p3Check1.Checked = False
                    .Button1.Visible = False
                    .Button2.Visible = False
                Else
                    .p3_Label10.Visible = True
                    .p3Check1.Visible = False
                    .Button1.Visible = True
                    If Page3Edit Then
                        .Button1.Text = "OK"
                    Else
                        .Button1.Text = "Edit"
                    End If
                    .Button2.Visible = True
                    .Button2.Enabled = False
                    .Button2.Text = "Cancel"
                End If
            End If
        End With 'oServObj
    End Sub 'ActionOnTabPage3_Click 
    Private Sub GetTimeSlipBalance()
        Dim tst As Integer = 0
        Dim tsut As Integer = 0
        Dim tc As Integer
        If dsBillInfo.Tables(0).Rows.Count > 0 Then
            'With thisform.pageframe1.page2.gsel1
            For tc = 0 To dsTimeSlip.Tables(0).Rows.Count - 1 'alen(.dataray, 1)
                If dsTimeSlip.Tables(0).Rows(tc)(20) > 0 Then '.dataray[tc,21]>0
                    tst = tst + dsTimeSlip.Tables(0).Rows(tc)(4) * dsTimeSlip.Tables(0).Rows(tc)(16) '(.dataray[tc,5]*.dataray[tc,17])
                    tsut = tsut + dsTimeSlip.Tables(0).Rows(tc)(4) '.dataray[tc,5]
                End If
            Next
            With oServObj
                .Text3.Text = dsBillInfo.Tables(0).Rows(0)(19) - tst 'thisform.pageframe1.page3.gsel1.dataray[1,20]-tst
                .Text7.Text = tsut
                .Text8.Text = tst
            End With
        End If
    End Sub

    Friend Sub ActionOn_p2Check2_CheckedChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)


        With oServObj
            If .p2Check2.Checked Then
                .p2Label14.Visible = True
                .p2Label13.Visible = True
                .p2Label17.Visible = True
                .p2Label15.Visible = True
                .p2Label16.Visible = True
                .combo4.Visible = True
                .combo4.Enabled = True
                '.HTextBox6.Visible = True
                .p2Modi2.Visible = True
                .p2Text7.Visible = True
                .p2Text6.Visible = True
                .Modi_Label.Visible = True
                .DateTimePicker6.Visible = True
                .p2Check3.Visible = True
                .p2Label11.Visible = True
                .HTextBox6.Visible = True
                dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(20) = _
                    dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(26)
            Else
                .p2Label14.Visible = False
                .p2Label13.Visible = False
                .p2Label17.Visible = False
                .p2Label15.Visible = False
                .p2Label16.Visible = False
                .combo4.Visible = False
                '.HTextBox6.Visible = False
                .p2Modi2.Visible = False
                .p2Text7.Visible = False
                .p2Text6.Visible = False
                .Modi_Label.Visible = False
                .DateTimePicker6.Visible = False
                .p2Check3.Visible = False
                .p2Label11.Visible = False
                .HTextBox6.Visible = False
                'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),15]=""
                dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(14) = ""
                'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),16]=""
                dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(15) = ""
                'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),17]=0
                dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(16) = 0
                'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),18]=""
                dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(17) = ""
                'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),19]=""
                dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(18) = ""
                'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),20]=""
                dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(19) = ""
                'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),21]=0
                dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(20) = 0
                'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),22]=""
                dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(21) = ""
                '*hisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),23]=""
                'thisform.pageframe1.page2.gsel1.dataray[max(1,thisform.pageframe1.page2.gsel1.list.ListIndex),23]=0
                dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(22) = 0
            End If
        End With
    End Sub
    Private Sub LoadRays()
        Dim oConnection As New OdbcConnection(strconn)
        Dim tq As String = ""
        Dim Kounter As Integer = 0
        Dim daRays As New OdbcDataAdapter
        Dim dsRays As New DataSet

        Try 'to open a connection to the database
            oConnection.Open()
            oCmd = oConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try

        If gbImplementBilling Then
            Dim pclibrayxml As String
            If "" = m_procodefil Then
                pclibrayxml = addbs(progpath) + "proccodelib.xml"
            Else
                pclibrayxml = m_procodefil
            End If
            If isfile(pclibrayxml) And Not (gbImplementBilling And gbHaveEZClaimServer) Then
                'xmltoarray(filetostr(pclibrayxml), "groupform.productcodes")
                xmltoarray(pclibrayxml, "groupform.productcodes")
            Else
                tq = "SELECT ProcDescription, ProcCode, ProcProductCode, isnull(ProcModifier,'') as ProcModifier, ProcCharge, ProcID  FROM [EZCLAIM BILLING]...[Procedure Code Library] as b ORDER BY b.ProcCode"
                Try
                    oCmd.CommandText = tq
                    daRays.SelectCommand = oCmd
                    daRays.Fill(dsRays, "Rays")
                Catch ex As Exception
                    MsgBox("Error: Unable to access [EZCLAIM BILLING]...[Procedure Code Library] " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Load EZclaim Billing Codes")
                End Try
                Dim z As Integer = 0
                If dsRays.Tables("Rays").Rows.Count > 0 Then
                    Dim rowRay As DataRow
                    ReDim ProductCodes(dsRays.Tables("Rays").Rows.Count - 1)
                    For Each rowRay In dsRays.Tables("Rays").Rows
                        ProductCodes(z).ProcDescription = rowRay("ProcDescription").trim
                        ProductCodes(z).ProcCode = rowRay("ProcCode").trim
                        ProductCodes(z).ProcProductCode = rowRay("ProcProductCode").trim
                        ProductCodes(z).ProcModifer = rowRay("ProcModifier").trim
                        ProductCodes(z).ProcCharge = rowRay("ProcCharge")
                        ProductCodes(z).ProcID = rowRay("ProcID")
                        z = z + 1
                    Next
                End If
                'thisform.productcodes[z,1]=padr(orays.fields(0).value,50)+" "+padr(orays.fields(1).value,10)+" "+padr(orays.fields(2).value,18)+" "+padr(iif(isnull(orays.fields(3).value),"",orays.fields(3).value),8)+" "+str(orays.fields(4).value,9,2)
            End If
        End If

        tq = "select item from piklist where upper(rtrim(fieldd))='ENROLL.STATUS'"
        Try
            oCmd.CommandText = tq
            daRays.SelectCommand = oCmd
            daRays.Fill(dsRays, "EnrollStatus")
        Catch ex As Exception
            MsgBox("Error: Unable to select from table Piklist for Enroll.Status " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select from Piklist")
        End Try
        If dsRays.Tables("EnrollStatus").Rows.Count > 0 Then
            ReDim EnrollStatusRay(dsRays.Tables("EnrollStatus").Rows.Count - 1)
            Dim z As Integer = 0
            Dim rowRay As DataRow
            For Each rowRay In dsRays.Tables("EnrollStatus").Rows
                EnrollStatusRay(z) = rowRay("item").trim
                z = z + 1
            Next
        Else
            ReDim EnrollStatusRay(0)
            EnrollStatusRay(0) = ""
        End If


        tq = "select item from piklist where upper(rtrim(fieldd))='ENROLL.PROGTYPE'"
        Try
            oCmd.CommandText = tq
            daRays.SelectCommand = oCmd
            daRays.Fill(dsRays, "EnrollProgType")
        Catch ex As Exception
            MsgBox("Error: Unable to select from table Piklist for Enroll.ProgType " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select from Piklist")
        End Try
        If dsRays.Tables("EnrollProgType").Rows.Count > 0 Then
            ReDim EnrollProgTypeRay(dsRays.Tables("EnrollProgType").Rows.Count - 1)
            Dim z As Integer = 0
            Dim rowRay As DataRow
            For Each rowRay In dsRays.Tables("EnrollProgType").Rows
                EnrollProgTypeRay(z) = rowRay("item").trim
                z = z + 1
            Next
        Else
            ReDim EnrollProgTypeRay(0)
            EnrollProgTypeRay(0) = ""
        End If

        tq = "select item from piklist where upper(rtrim(fieldd))='ENROLL.PROGLOC'"
        Try
            oCmd.CommandText = tq
            daRays.SelectCommand = oCmd
            daRays.Fill(dsRays, "EnrollProgLoc")
        Catch ex As Exception
            MsgBox("Error: Unable to select from table Piklist for enroll.progloc " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select from Piklist")
        End Try
        If dsRays.Tables("EnrollProgLoc").Rows.Count > 0 Then
            ReDim EnrollProgLocRay(dsRays.Tables("EnrollProgLoc").Rows.Count - 1)
            Dim z As Integer = 0
            For z = 0 To dsRays.Tables("EnrollProgLoc").Rows.Count - 1
                EnrollProgLocRay(z) = dsRays.Tables("EnrollProgLoc").Rows(z)(0).Trim
            Next
            'Dim rowRay As DataRow
            'For Each rowRay In dsRays.Tables("EnrollProgType").Rows
            '    EnrollProgLocRay(z) = rowRay("item").trim
            '    z = z + 1
            'Next
        Else
            ReDim EnrollProgLocRay(0)
            EnrollProgLocRay(0) = ""
        End If

        tq = "select item from piklist where rtrim(fieldd)='CLIENTS.COUNTY'"
        Try
            oCmd.CommandText = tq
            daRays.SelectCommand = oCmd
            daRays.Fill(dsRays, "County")
        Catch ex As Exception
            MsgBox("Error: Unable to select from table Piklist for clients.county " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select from Piklist")
        End Try
        If dsRays.Tables("County").Rows.Count > 0 Then
            ReDim CountyRay(dsRays.Tables("County").Rows.Count - 1)
            Dim z As Integer = 0
            Dim rowRay As DataRow
            For Each rowRay In dsRays.Tables("County").Rows
                CountyRay(z) = rowRay("item").trim
                z = z + 1
            Next
        Else
            ReDim CountyRay(0)
            CountyRay(0) = ""
        End If

        tq = "select item from piklist where rtrim(fieldd)='BILLING UNIT TYPES'"
        Try
            oCmd.CommandText = tq
            daRays.SelectCommand = oCmd
            daRays.Fill(dsRays, "UnitTypes")
        Catch ex As Exception
            MsgBox("Error: Unable to select from table Piklist for Billing Unit Types " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select from Piklist")
        End Try
        If dsRays.Tables("UnitTypes").Rows.Count > 0 Then
            ReDim UnitTypeRay(dsRays.Tables("UnitTypes").Rows.Count - 1)
            Dim z As Integer = 0
            Dim rowRay As DataRow
            For Each rowRay In dsRays.Tables("UnitTypes").Rows
                UnitTypeRay(z) = rowRay("item").trim
                z = z + 1
            Next
        Else
            ReDim UnitTypeRay(0)
            UnitTypeRay(0) = ""
        End If

        tq = "select item from piklist where rtrim(fieldd)='FUNDING SOURCE'"
        Try
            oCmd.CommandText = tq
            daRays.SelectCommand = oCmd
            daRays.Fill(dsRays, "FundingSource")
        Catch ex As Exception
            MsgBox("Error: Unable to select from table Piklist for Funding Source " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select from Piklist")
        End Try
        If dsRays.Tables("FundingSource").Rows.Count > 0 Then
            ReDim FundSrcRay(dsRays.Tables("FundingSource").Rows.Count - 1)
            Dim z As Integer = 0
            Dim rowRay As DataRow
            For Each rowRay In dsRays.Tables("FundingSource").Rows
                FundSrcRay(z) = rowRay("item").trim
                z = z + 1
            Next
        Else
            ReDim FundSrcRay(0)
            FundSrcRay(0) = ""
        End If

        tq = "select item from piklist where rtrim(fieldd)='BILLING FREQUENCY'"
        Try
            oCmd.CommandText = tq
            daRays.SelectCommand = oCmd
            daRays.Fill(dsRays, "BillFreq")
        Catch ex As Exception
            MsgBox("Error: Unable to select from table Piklist for Billing Frequency " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select from Piklist")
        End Try
        If dsRays.Tables("BillFreq").Rows.Count > 0 Then
            ReDim BillFreqRay(dsRays.Tables("BillFreq").Rows.Count - 1)
            Dim z As Integer = 0
            Dim rowRay As DataRow
            For Each rowRay In dsRays.Tables("BillFreq").Rows
                BillFreqRay(z) = rowRay("item").trim
                z = z + 1
            Next
        Else
            ReDim BillFreqRay(0)
            BillFreqRay(0) = ""
        End If
        dsRays.Clear()
        dsRays.Dispose()
        dsRays = Nothing
        daRays.Dispose()
        daRays = Nothing

    End Sub


    Friend Sub ActionOn_ComboBox2_SelectedIndexChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            If Not LoadingForm Then
                'If UnitTypeRay(.ComboBox2.SelectedIndex).Trim = "D - Day" Or _
                '   UnitTypeRay(.ComboBox2.SelectedIndex).Trim = "U - Unit" Or _
                '   UnitTypeRay(.ComboBox2.SelectedIndex).Trim = "H - Hour" Then
                If UnitTypeRay(.p2Combo1.SelectedIndex).Trim = "D - Day" Or _
                   UnitTypeRay(.p2Combo1.SelectedIndex).Trim = "U - Unit" Or _
                   UnitTypeRay(.p2Combo1.SelectedIndex).Trim = "H - Hour" Then
                    .p2Label1.Visible = True
                    .p2Label2.Visible = True
                    .tsTimeIn.Visible = True
                    .tsTimeOut.Visible = True
                Else
                    .p2Label1.Visible = False
                    .p2Label2.Visible = False
                    .tsTimeIn.Visible = False
                    .tsTimeOut.Visible = False
                End If
                'With thisform.pageframe1.page2.gsel1
                '.dataray[max(1,.list.ListIndex),18]=subs(thisform.pageframe1.page2.combo1.Value,1,1)
                If InEditOrInsert Then
                    dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(17) = _
                        UnitTypeRay(.Combo2.SelectedIndex).Substring(0, 1)
                End If
            End If
        End With 'oServObj
    End Sub 'ActionOnComboBox2_SelectedIndexChanged

    Friend Sub ActionOn_CheckBox1_CheckedChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            'If .CheckBox1.CheckState = CheckState.Checked Then
            If .p2Check1.CheckState = CheckState.Checked Then
                .p2Label6.Text = "Covers"
                .p2Label7.Text = "Through"
            Else
                .p2Label6.Text = "Date Written"
                .p2Label7.Text = "Service Provided"
            End If
        End With 'oServObj
    End Sub 'ActionOnCheckBox1_CheckedChanged 

    Friend Sub ActionOn_p2Check3_CheckedChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            If .p2Check3.CheckState = CheckState.Checked Then
                dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(21) = #1/1/1900#
                .DateTimePicker6.Value = #1/1/1900#
            End If
        End With 'oServObj

    End Sub 'ActionOnp2Check3_CheckedChanged 

    Friend Sub ActionOn_Provider_Combo_SelectedIndexChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        ' 6. prov_key, 
        If InEditOrInsert Then
            dsBillInfo.Tables(0).Rows(0)(6) = AllProviders(oServObj.provider_combo.SelectedIndex).ProvKey
        End If

    End Sub 'ActionOnProvider_Combo_SelectedIndexChanged 

    Friend Sub ActionOn_Combo4_SelectedIndexChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            If InEditOrInsert Then
                If .combo4.SelectedIndex >= 0 Then 'this.ListIndex > 0 Then
                    'With thisform.pageframe1.page3
                    dsBillInfo.Tables(0).Rows(0)(15) = ProductCodes(.combo4.SelectedIndex).ProcCode
                    dsBillInfo.Tables(0).Rows(0)(16) = ProductCodes(.combo4.SelectedIndex).ProcProductCode
                    dsBillInfo.Tables(0).Rows(0)(20) = ProductCodes(.combo4.SelectedIndex).ProcCharge
                    dsBillInfo.Tables(0).Rows(0)(25) = ProductCodes(.combo4.SelectedIndex).ProcModifer
                    dsBillInfo.Tables(0).Rows(0)(27) = ProductCodes(.combo4.SelectedIndex).ProcID
                    .Text1.Text = ProductCodes(.combo4.SelectedIndex).ProcCode
                    .Text2.Text = ProductCodes(.combo4.SelectedIndex).ProcProductCode
                    .Text5.Text = ProductCodes(.combo4.SelectedIndex).ProcCharge
                    .Modi1.Text = ProductCodes(.combo4.SelectedIndex).ProcModifer
                Else
                    dsBillInfo.Tables(0).Rows(0)(15) = ""
                    dsBillInfo.Tables(0).Rows(0)(16) = ""
                    dsBillInfo.Tables(0).Rows(0)(20) = 0
                    dsBillInfo.Tables(0).Rows(0)(25) = ""
                    dsBillInfo.Tables(0).Rows(0)(27) = ""
                    .Text1.Text = ""
                    .Text2.Text = ""
                    .Text5.Text = ""
                    .Modi1.Text = ""
                End If
            End If
        End With 'oServObj
    End Sub 'ActionOnCombo4_SelectedIndexChanged 

    Friend Sub ActionOn_p3Combo1_SelectedIndexChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)


        If InEditOrInsert Then
            dsBillInfo.Tables(0).Rows(0)(22) = UnitTypeRay(oServObj.p3Combo1.SelectedIndex).Substring(0, 1)
        End If

    End Sub 'ActionOnp3Combo1_SelectedIndexChanged 

    Friend Sub ActionOn_p3Combo2_SelectedIndexChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        If InEditOrInsert Then
            dsBillInfo.Tables(0).Rows(0)(23) = FundSrcRay(oServObj.p3Combo2.SelectedIndex)
        End If

    End Sub 'ActionOnp3Combo2_SelectedIndexChanged 

    Friend Sub ActionOn_p3Combo3_SelectedIndexChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        If InEditOrInsert Then
            dsBillInfo.Tables(0).Rows(0)(21) = BillFreqRay(oServObj.p3Combo3.SelectedIndex)
        End If

    End Sub 'ActionOnp3Combo3_SelectedIndexChanged 

    Friend Sub ActionOn_Button1_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            If .Button1.Text = "Edit" Then
                InEditOrInsert = True
                Page3Edit = True
                dsBillInfo.Tables(0).Rows(0).BeginEdit()
                dsBillInfo.Tables(0).Rows(0)(9) = dsServObj.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(16)
                .Button2.Enabled = True
                .Button1.Text = "OK"
                biEnabler(True)
            ElseIf .Button1.Text = "OK" Then
                InEditOrInsert = False
                Page3Edit = False
                dsBillInfo.Tables(0).Rows(0).EndEdit()
                daBillInfo.Update(dsBillInfo.Tables(0))
                .Button2.Enabled = False
                .Button1.Text = "Edit"
                biEnabler(False)
                GetTimeSlipBalance()
            ElseIf .Button1.Text = "Create" Then
                'dsBillInfo.Tables(0).Rows(0).BeginEdit()
                dsBillInfo.Tables(0).Rows(0)(9) = dsServObj.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(16)
                Page3Edit = False
                dsServObj.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(26) = dsBillInfo.Tables(0).Rows(0)(dsBillInfo.Tables(0).Columns.Count - 1)
                'thisform.pageframe1.page1.gsel1.postedits()
                biEnabler(False)
                dsBillInfo.Tables(0).Rows(0).EndEdit()
                daBillInfo.Update(dsBillInfo.Tables(0))
                InEditOrInsert = False
            End If
        End With 'oServObj

    End Sub

    Friend Sub ActionOn_Button2_Click _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            Page3Edit = False
            InEditOrInsert = False
            biEnabler(False)
            .BindingContext(dsBillInfo.Tables(0)).CancelCurrentEdit()
            dsBillInfo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            If .Button1.Text = "Create" Then
                dsServObj.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(26) = 0
                .p3Check1.Checked = False
                .Button1.Enabled = False
                .p3Check1.Enabled = True
                Try
                    .BindingContext(dsBillInfo.Tables(0)).RemoveAt(0)
                Catch ex As Exception
                End Try
                InEditOrInsert = False
                .DateTimePicker1.Value = Now
                .DateTimePicker2.Value = Now
                .status_Combo.SelectedIndex = -1
                .progtype_Combo.SelectedIndex = -1
                .ru_combo.SelectedIndex = -1
                .progloc_combo.SelectedIndex = -1
                .provider_combo.SelectedIndex = -1
                .combo4.SelectedIndex = -1
                .p3Combo1.SelectedIndex = -1
                .p3Combo2.SelectedIndex = -1
                .p3Combo3.SelectedIndex = -1
                .title_Text.Text = ""
                .subtitle_Text.Text = ""
                .HTextBox1.Text = ""
            Else
                dsBillInfo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
                If .Button1.Text = "OK" Then
                    .Button1.Text = "Edit"
                End If
                .Button1.Enabled = True
                .p3Check1.Enabled = False
            End If
        End With 'oServObj

    End Sub 'ActionOnButton2_Click 

    Friend Sub ActionOn_Combo2_SelectedIndexChanged _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        If Not InCycleMe Then
            CycleRefresh()
            CycleMe()
        End If

    End Sub 'ActionOnCombo2_SelectedIndexChanged 

    Friend Sub ActionOn_p2Check1_CheckedChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        With oServObj
            If .p2Check1.Checked Then
                .p2Label6.Text = "Covers"
                .p2Label7.Text = "Through"
            Else
                .p2Label6.Text = "Date Written"
                .p2Label7.Text = "Service Provided"
            End If
        End With 'oServObj

    End Sub 'ActionOnp2Check1_CheckedChanged 

    Friend Sub ActionOn_p2Combo1_SelectedIndexChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        If Not LoadingForm Then
            With oServObj
                If .p2Combo1.Items(.p2Combo1.SelectedIndex).Trim = "D - Day" Or _
                   .p2Combo1.Items(.p2Combo1.SelectedIndex).Trim = "U - Unit" Or _
                   .p2Combo1.Items(.p2Combo1.SelectedIndex).Trim = "H - Hour" Then
                    .p2Label1.Visible = True
                    .p2Label2.Visible = True
                    .tsTimeIn.Visible = True
                    .tsTimeOut.Visible = True
                Else
                    .p2Label1.Visible = False
                    .p2Label2.Visible = False
                    .tsTimeIn.Visible = False
                    .tsTimeOut.Visible = False
                End If
                If InEditOrInsert Then
                    dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(17) = _
                        .p2Combo1.Items(.p2Combo1.SelectedIndex).substring(0, 1)
                End If
            End With 'oServObj
        End If

    End Sub 'ActionOnp2Combo1_SelectedIndexChanged 

    Friend Sub ActionOn_p2Combo4_SelectedIndexChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        ' 0. actiondate,
        ' 1. ts_status, 
        ' 2. timein, 
        ' 3. timeout, 
        ' 4. units, 
        ' 5. notes, 
        ' 6. signature, 
        ' 7. coversthru, 
        ' 8. signoffdate, 
        ' 9. servobj_key, 
        '10. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as writer,
        '11. resp_key, 
        '12. date_range, 
        '13. revisiondate, 
        '14. bilprocedu, 
        '15. bilproduct, 
        '16. bilunitcost, 
        '17. bilunitmsur, 
        '18. bilprovr_key, 
        '19. bilcomments, 
        '20. enroll_key, 
        '21. bilexpdate, 
        '22. bilprocmodi, 
        '23. bilprockey, 
        '24. timeslip_key()
        If InEditOrInsert Then
            With oServObj
                If .p2Combo4.SelectedIndex >= 0 Then
                    dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(14) = _
                        ProductCodes(.p2Combo4.SelectedIndex).ProcCode '[this.ListIndex,2]
                    dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(15) = _
                        ProductCodes(.p2Combo4.SelectedIndex).ProcProductCode 'thisform.productcodes[this.ListIndex,3]
                    dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(16) = _
                        ProductCodes(.p2Combo4.SelectedIndex).ProcCharge
                    dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(22) = _
                        ProductCodes(.p2Combo4.SelectedIndex).ProcModifer 'thisform.productcodes[this.ListIndex,4]
                    dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(23) = _
                        ProductCodes(.p2Combo4.SelectedIndex).ProcID 'thisform.productcodes[this.ListIndex,6]
                    .p2Text7.Text = ProductCodes(.p2Combo4.SelectedIndex).ProcCode
                    .HTextBox6.Text = ProductCodes(.p2Combo4.SelectedIndex).ProcProductCode
                    .p2Text6.Text = ProductCodes(.p2Combo4.SelectedIndex).ProcCharge
                    .p2Modi2.Text = ProductCodes(.p2Combo4.SelectedIndex).ProcModifer
                Else
                    dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(14) = ""
                    dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(15) = ""
                    dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(16) = 0
                    dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(22) = ""
                    dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(23) = 0
                    .p2Text7.Text = ""
                    .HTextBox6.Text = ""
                    .p2Text6.Text = ""
                    .p2Modi2.Text = ""
                End If
                .p2Text7.Refresh()
                .HTextBox6.Refresh()
                .p2Text6.Refresh()
                .p2Modi2.Refresh()
            End With 'oServObj
        End If
    End Sub 'ActionOnp2Combo4_SelectedIndexChanged 

    Friend Sub ActionOn_tsWrittenBy_SelectedIndexChanged _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        If InEditOrInsert Then
            With oServObj
                Dim zed As Integer
                For zed = 0 To allStaff.GetUpperBound(0)
                    If allStaff(zed).StaffName = .tsWrittenBy.Items(.tsWrittenBy.SelectedIndex) Then
                        dsTimeSlip.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(11) = allStaff(zed).StaffKey
                        Exit For
                    End If
                Next
            End With 'oServObj
        End If
    End Sub 'ActionOntsWrittenBy_SelectedIndexChanged 

    Friend Sub ActionOn_ProgType_Combo_SelectedIndexChanged _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        If InEditOrInsert Then
            dsBillInfo.Tables(0).Rows(0)(4) = EnrollProgTypeRay(oServObj.progtype_Combo.SelectedIndex)
        End If

    End Sub 'ActionOnProgType_Combo_SelectedIndexChanged 

    Friend Sub ActionOn_ProgLoc_combo_SelectedIndexChanged _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        If InEditOrInsert Then
            dsBillInfo.Tables(0).Rows(0)(5) = EnrollProgLocRay(oServObj.progloc_combo.SelectedIndex)
        End If

    End Sub 'ActionOnProgLoc_combo_SelectedIndexChanged 

    Friend Sub ActionOn_RuCombo_SelectedIndexChanged _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        If InEditOrInsert Then
            dsBillInfo.Tables(0).Rows(0)(10) = CountyRay(oServObj.ru_combo.SelectedIndex)
        End If

    End Sub 'ActionOnRuCombo_SelectedIndexChanged

    Friend Sub ActionOn_Status_Combo_SelectedIndexChanged _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        If InEditOrInsert Then
            dsBillInfo.Tables(0).Rows(0)(13) = EnrollStatusRay(oServObj.status_Combo.SelectedIndex)
        End If

    End Sub 'ActionOnStatus_Combo_SelectedIndexChanged

    Friend Sub ActionOn_Combo3_SelectedIndexChanged _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        If Not InCycleMe Then
            CycleRefresh()
            CycleMe()
        End If

    End Sub 'ActionOnCombo3_SelectedIndexChanged 

    Friend Sub ActionOn_p3Check1_CheckedChanged _
            (ByVal sender As System.Object, _
             ByVal e As System.EventArgs)

        InEditOrInsert = True
        With oServObj
            If .p3Check1.Checked Then
                Try
                    .BindingContext(dsBillInfo.Tables(0)).EndCurrentEdit()
                    .BindingContext(dsBillInfo.Tables(0)).Position = .BindingContext(dsBillInfo.Tables(0)).Count - 1
                    .BindingContext(dsBillInfo.Tables(0)).AddNew()
                    .BindingContext(dsBillInfo.Tables(0)).Position = .BindingContext(dsBillInfo.Tables(0)).Count - 1
                    Dim NewRowDex As Integer = .BindingContext(dsBillInfo.Tables(0)).Position
                    ' 0. 0 as wtfc, 
                    ' 1. code1, 
                    ' 2. code2, 
                    ' 3. code3, 
                    ' 4. progloc, 
                    ' 5. progtype, 
                    ' 6. prov_key, 
                    ' 7. provider, 
                    ' 8. reascomp, 
                    ' 9. resp_key, 
                    '10. ru, 
                    '11. start, 
                    '12. endd, 
                    '13. status, 
                    '14. title, 
                    '15. bilprocedu, 
                    '16. bilproduct, 
                    '17. bilapproved, 
                    '18. bildollaralloc, 
                    '19. bildollarapprvd, 
                    '20. bilunitcost, 
                    '21. bilfreq, 
                    '22. bilunitmsur, 
                    '23. bilfundsrc, 
                    '24. notes, 
                    '25. bilprocmodi, 
                    '26. subtitle, 
                    '27. bilprockey, 
                    '28. groupat_key, 
                    dsBillInfo.Tables(0).Rows(NewRowDex)(0) = 0
                    dsBillInfo.Tables(0).Rows(NewRowDex)(1) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(2) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(3) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(4) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(5) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(6) = 0
                    dsBillInfo.Tables(0).Rows(NewRowDex)(7) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(8) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(9) = 0
                    dsBillInfo.Tables(0).Rows(NewRowDex)(10) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(11) = Now
                    dsBillInfo.Tables(0).Rows(NewRowDex)(12) = DateAdd(DateInterval.Month, 1, Now)
                    dsBillInfo.Tables(0).Rows(NewRowDex)(13) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(14) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(15) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(16) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(17) = False
                    dsBillInfo.Tables(0).Rows(NewRowDex)(18) = 0
                    dsBillInfo.Tables(0).Rows(NewRowDex)(19) = 0
                    dsBillInfo.Tables(0).Rows(NewRowDex)(20) = 0
                    dsBillInfo.Tables(0).Rows(NewRowDex)(21) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(22) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(23) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(24) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(25) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(26) = ""
                    dsBillInfo.Tables(0).Rows(NewRowDex)(27) = 0
                    dsBillInfo.Tables(0).Rows(NewRowDex)(28) = 0
                    dsBillInfo.Tables(0).Rows(NewRowDex)(29) = -1

                    .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsBillInfo.Tables(0)).Count - 1
                    .GSel1.DataGrid.Refresh()
                    .Refresh()
                    dsBillInfo.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(29) = GetaKey("enroll")
                Catch ex As Exception

                End Try
                biEnabler(True)
            End If
        End With 'oServObj

    End Sub 'ActionOnp3Check1_CheckedChanged 

    Friend Sub ActionOn_Title_Text_GotFocus _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        With oServObj
            .btnSpellChkr.Enabled = True
            TextToCheck = .title_Text.Text
            ControlBeingChecked = .title_Text
        End With 'oServObj

    End Sub 'ActionOnTitle_Text_GotFocus 

    Friend Sub ActionOn_Subtitle_Text_GotFocus _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        With oServObj
            .btnSpellChkr.Enabled = True
            TextToCheck = .subtitle_Text.Text
            ControlBeingChecked = .subtitle_Text
        End With 'oServObj

    End Sub 'ActionOnSubtitle_Text_GotFocus 

    Friend Sub ActionOn_HTextBox1_GotFocus _
            (ByVal sender As Object, _
             ByVal e As System.EventArgs)

        With oServObj
            .btnSpellChkr.Enabled = True
            TextToCheck = .HTextBox1.Text
            ControlBeingChecked = .HTextBox1
        End With 'oServObj

    End Sub 'ActionOnHTextBox1_GotFocus 

End Class




