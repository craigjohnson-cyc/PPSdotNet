Imports System
Public Class cusBehaviorNCareObj

    Friend HoldPos As Integer
    Friend Structure struInterv
        Friend intervtype As String
        Friend shortdesc As String
        Friend linktype As String
        Friend intervention As String
        Friend intervention_code As Integer
        Friend intervention_desc As String
        Friend trainobj_linkkey As String
        Friend so_instruct As String
        Friend so_notes As String
        Friend so_cyclemon As Integer
        Friend so_cycleday As Integer
        Friend signoff_cyclemon As Integer
        Friend signoff_cycleday As Integer
        Friend so_title As String
        Friend so_resp_key As Integer
        Friend so_discipline As String
        Friend so_signoff As Integer
        Friend medication As String
        Friend dosage As String
        Friend route As String
        Friend frequency As String
        Friend psychotrop As Boolean
        Friend antidepress As Boolean
        Friend seffects As String
        Friend rx_notes As String
        Friend devicetype As String
        Friend domainn As String
        Friend namenumber As String
        Friend replaclife As String
        Friend mainttype As String
        Friend maintsched As String
        Friend how2get1 As String
        Friend careplanlibkey As Integer
        Friend NurseInterv_key As Integer
        Friend libnintervlink_key As Integer
        Friend objkey As Integer
    End Structure
    Friend teststring As String
    Friend InterventionRay() As struInterv
    Friend CurrPageNo, IntervCount, NbrOfPages As Integer
    Friend LinkTypeRay() As String
    Friend DescRay() As String
    Friend CPSelectedInterv() As Boolean
    Friend CPObjNo() As String
    Friend CPOBJKey() As Integer
    Friend SObjNo() As String
    Friend origHeight As Integer
    Friend origWidth As Integer
    Friend MouseIsDown = 0
    Friend rStartDate, rEndDate As Date
    Friend DupObjMsg As String = "This Objective Number has been used, please enter a different Objective Number"
    Friend DupObjTitle As String = "Duplicate Objective Number"

    Friend WithEvents NCareObjForm As NCareObj


    Friend Sub ActionOnNew(ByVal pLinkTypeRay() As String, ByVal pDescRay() As String, ByVal pCPSelectedInterv() As Boolean, ByVal pCPObjNo() As String, ByVal pCPObjKey() As Integer, ByVal pSObjNo() As String, ByVal pStartDate As Date, ByVal pEndDate As Date)

        ReDim LinkTypeRay(pLinkTypeRay.GetUpperBound(0))
        ReDim DescRay(pDescRay.GetUpperBound(0))
        LinkTypeRay = pLinkTypeRay
        DescRay = pDescRay
        CPSelectedInterv = pCPSelectedInterv
        CPObjNo = pCPObjNo
        CPOBJKey = pCPObjKey
        SObjNo = pSObjNo
        rStartDate = pStartDate
        rEndDate = pEndDate

    End Sub 'ActionOnNew

    Friend Sub ActionOnNCareObj_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim z As Integer

        'NCareObjForm = PPSmain.NCareObj

        With NCareObjForm
            .Visible = False
            origHeight = .Height
            origWidth = .Width
            origHeight = .ClientSize.Height
            origWidth = .ClientSize.Width
            .Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            .Width = PPSMainForm.ClientRectangle.Width
            .Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            .Left = 0

            ResizeMe2(NCareObjForm)

            .Text = .Text + openfirst
            .Label25.Text = .Label25.Text + openfirst

            HideCheckBoxes()

            CurrPageNo = 1

            IntervCount = LinkTypeRay.GetUpperBound(0) 'alen(careplanform.interventionray, 1)
            'IntervCount = interventionray(0).getupperbound(0) 'alen(careplanform.interventionray, 1)
            NbrOfPages = Math.Ceiling(IntervCount / 20) '.ceiling 'ceiling(alen(careplanform.interventionray, 1) / 10)

            For z = 0 To NursingCarePlanForm.cpselectedinterv.getupperbound(0) ' alen(careplanform.cpselectedinterv, 1)
                CPSelectedInterv(z) = True
            Next

            If NbrOfPages > 1 Then
                .btnNext.Visible = True
                .btnPrev.Visible = True
                .btnPrev.Enabled = False
            Else
                .btnNext.Visible = False
                .btnPrev.Visible = False
            End If
        End With 'NCareObjForm

        If IntervCount > 19 Then
            For z = 0 To 19
                PopulateCheckBox(z)
            Next
        Else
            For z = 0 To IntervCount
                PopulateCheckBox(z)
            Next
        End If

    End Sub 'ActionOnNCareObj_Load
    Private Sub HideCheckBoxes()
        With NCareObjForm
            .CheckBox1.Visible = False
            .Text1.Visible = False
            .CheckBox2.Visible = False
            .Text2.Visible = False
            .CheckBox3.Visible = False
            .Text3.Visible = False
            .CheckBox4.Visible = False
            .Text4.Visible = False
            .CheckBox5.Visible = False
            .Text5.Visible = False
            .CheckBox6.Visible = False
            .Text6.Visible = False
            .CheckBox7.Visible = False
            .Text7.Visible = False
            .CheckBox8.Visible = False
            .Text8.Visible = False
            .CheckBox9.Visible = False
            .Text9.Visible = False
            .CheckBox10.Visible = False
            .Text10.Visible = False
            .CheckBox11.Visible = False
            .Text11.Visible = False
            .CheckBox12.Visible = False
            .Text12.Visible = False
            .CheckBox13.Visible = False
            .Text13.Visible = False
            .CheckBox14.Visible = False
            .Text14.Visible = False
            .CheckBox15.Visible = False
            .Text15.Visible = False
            .CheckBox16.Visible = False
            .Text16.Visible = False
            .CheckBox17.Visible = False
            .Text17.Visible = False
            .CheckBox18.Visible = False
            .Text18.Visible = False
            .CheckBox19.Visible = False
            .Text19.Visible = False
            .CheckBox20.Visible = False
            .Text20.Visible = False

            .Label1.Visible = False
            .Label2.Visible = False
            .Label3.Visible = False
            .Label4.Visible = False
            .Label5.Visible = False
            .Label7.Visible = False
            .Label8.Visible = False
            .Label9.Visible = False
            .Label10.Visible = False
            .Label11.Visible = False
            .Label12.Visible = False
            .Label13.Visible = False
            .Label14.Visible = False
            .Label15.Visible = False
            .Label16.Visible = False
            .Label17.Visible = False
            .Label18.Visible = False
            .Label19.Visible = False
            .Label20.Visible = False
        End With 'NCareObjForm

    End Sub
    Private Sub PopulateCheckBox(ByRef Kount As Integer)

        Dim x As Integer = Kount Mod 20

        With NCareObjForm
            If x = 0 Then
                .CheckBox1.Checked = CPSelectedInterv(Kount)
                .CheckBox1.Text = DescRay(Kount)
                .CheckBox1.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text1.Visible = True
                End If
                .Label1.Visible = True
                .Label1.Text = LinkTypeRay(Kount)
            ElseIf x = 1 Then
                .CheckBox2.Checked = CPSelectedInterv(Kount)
                .CheckBox2.Text = DescRay(Kount)
                .CheckBox2.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text2.Visible = True
                End If
                .Label2.Visible = True
                .Label2.Text = LinkTypeRay(Kount)
            ElseIf x = 2 Then
                .CheckBox3.Checked = CPSelectedInterv(Kount)
                .CheckBox3.Text = DescRay(Kount)
                .CheckBox3.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text3.Visible = True
                End If
                .Label3.Visible = True
                .Label3.Text = LinkTypeRay(Kount)
            ElseIf x = 3 Then
                .CheckBox4.Checked = CPSelectedInterv(Kount)
                .CheckBox4.Text = DescRay(Kount)
                .CheckBox4.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text4.Visible = True
                End If
                .Label4.Visible = True
                .Label4.Text = LinkTypeRay(Kount)
            ElseIf x = 4 Then
                .CheckBox5.Checked = CPSelectedInterv(Kount)
                .CheckBox5.Text = DescRay(Kount)
                .CheckBox5.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text5.Visible = True
                End If
                .Label5.Visible = True
                .Label5.Text = LinkTypeRay(Kount)
            ElseIf x = 5 Then
                .CheckBox6.Checked = CPSelectedInterv(Kount)
                .CheckBox6.Text = DescRay(Kount)
                .CheckBox6.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text6.Visible = True
                End If
                .Label6.Visible = True
                .Label6.Text = LinkTypeRay(Kount)
            ElseIf x = 6 Then
                .CheckBox7.Checked = CPSelectedInterv(Kount)
                .CheckBox7.Text = DescRay(Kount)
                .CheckBox7.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text7.Visible = True
                End If
                .Label7.Visible = True
                .Label7.Text = LinkTypeRay(Kount)
            ElseIf x = 7 Then
                .CheckBox8.Checked = CPSelectedInterv(Kount)
                .CheckBox8.Text = DescRay(Kount)
                .CheckBox8.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text8.Visible = True
                End If
                .Label8.Visible = True
                .Label8.Text = LinkTypeRay(Kount)
            ElseIf x = 8 Then
                .CheckBox9.Checked = CPSelectedInterv(Kount)
                .CheckBox9.Text = DescRay(Kount)
                .CheckBox9.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text9.Visible = True
                End If
                .Label9.Visible = True
                .Label9.Text = LinkTypeRay(Kount)
            ElseIf x = 9 Then
                .CheckBox10.Checked = CPSelectedInterv(Kount)
                .CheckBox10.Text = DescRay(Kount)
                .CheckBox10.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text10.Visible = True
                End If
                .Label10.Visible = True
                .Label10.Text = LinkTypeRay(Kount)
            ElseIf x = 10 Then
                .CheckBox11.Checked = CPSelectedInterv(Kount)
                .CheckBox11.Text = DescRay(Kount)
                .CheckBox11.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text11.Visible = True
                End If
                .Label11.Visible = True
                .Label11.Text = LinkTypeRay(Kount)
            ElseIf x = 11 Then
                .CheckBox12.Checked = CPSelectedInterv(Kount)
                .CheckBox12.Text = DescRay(Kount)
                .CheckBox12.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text12.Visible = True
                End If
                .Label12.Visible = True
                .Label12.Text = LinkTypeRay(Kount)
            ElseIf x = 12 Then
                .CheckBox13.Checked = CPSelectedInterv(Kount)
                .CheckBox13.Text = DescRay(Kount)
                .CheckBox13.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text13.Visible = True
                End If
                .Label13.Visible = True
                .Label13.Text = LinkTypeRay(Kount)
            ElseIf x = 13 Then
                .CheckBox14.Checked = CPSelectedInterv(Kount)
                .CheckBox14.Text = DescRay(Kount)
                .CheckBox14.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text14.Visible = True
                End If
                .Label14.Visible = True
                .Label14.Text = LinkTypeRay(Kount)
            ElseIf x = 14 Then
                .CheckBox15.Checked = CPSelectedInterv(Kount)
                .CheckBox15.Text = DescRay(Kount)
                .CheckBox15.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text15.Visible = True
                End If
                .Label15.Visible = True
                .Label15.Text = LinkTypeRay(Kount)
            ElseIf x = 15 Then
                .CheckBox16.Checked = CPSelectedInterv(Kount)
                .CheckBox16.Text = DescRay(Kount)
                .CheckBox16.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text16.Visible = True
                End If
                .Label16.Visible = True
                .Label16.Text = LinkTypeRay(Kount)
            ElseIf x = 16 Then
                .CheckBox17.Checked = CPSelectedInterv(Kount)
                .CheckBox17.Text = DescRay(Kount)
                .CheckBox17.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text17.Visible = True
                End If
                .Label17.Visible = True
                .Label17.Text = LinkTypeRay(Kount)
            ElseIf x = 17 Then
                .CheckBox18.Checked = CPSelectedInterv(Kount)
                .CheckBox18.Text = DescRay(Kount)
                .CheckBox18.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text18.Visible = True
                End If
                .Label18.Visible = True
                .Label18.Text = LinkTypeRay(Kount)
            ElseIf x = 18 Then
                .CheckBox19.Checked = CPSelectedInterv(Kount)
                .CheckBox19.Text = DescRay(Kount)
                .CheckBox19.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text19.Visible = True
                End If
                .Label19.Visible = True
                .Label19.Text = LinkTypeRay(Kount)
            ElseIf x = 19 Then
                .CheckBox20.Checked = CPSelectedInterv(Kount)
                .CheckBox20.Text = DescRay(Kount)
                .CheckBox20.Visible = True
                If LinkTypeRay(Kount) = "SO" Or LinkTypeRay(Kount) = "TO" Then
                    .Text20.Visible = True
                End If
                .Label20.Visible = True
                .Label20.Text = LinkTypeRay(Kount)
            End If 'choices of x
        End With 'NCareObjForm
    End Sub

    Private Sub UpdateCPselectRays(ByRef Kount As Integer)

        Dim x As Integer = Kount Mod 20 'mod(Kount,10)

        With NCareObjForm
            If x = 0 Then
                CPSelectedInterv(Kount) = .CheckBox1.CheckState
                CPObjNo(Kount) = .Text1.Text
            ElseIf x = 1 Then
                CPSelectedInterv(Kount) = .CheckBox2.CheckState
                CPObjNo(Kount) = .Text2.Text
            ElseIf x = 2 Then
                CPSelectedInterv(Kount) = .CheckBox3.CheckState
                CPObjNo(Kount) = .Text3.Text
            ElseIf x = 3 Then
                CPSelectedInterv(Kount) = .CheckBox4.CheckState
                CPObjNo(Kount) = .Text4.Text
            ElseIf x = 4 Then
                CPSelectedInterv(Kount) = .CheckBox5.CheckState
                CPObjNo(Kount) = .Text5.Text
            ElseIf x = 5 Then
                CPSelectedInterv(Kount) = .CheckBox6.CheckState
                CPObjNo(Kount) = .Text6.Text
            ElseIf x = 6 Then
                CPSelectedInterv(Kount) = .CheckBox7.CheckState
                CPObjNo(Kount) = .Text7.Text
            ElseIf x = 7 Then
                CPSelectedInterv(Kount) = .CheckBox8.CheckState
                CPObjNo(Kount) = .Text8.Text
            ElseIf x = 8 Then
                CPSelectedInterv(Kount) = .CheckBox9.CheckState
                CPObjNo(Kount) = .Text9.Text
            ElseIf x = 9 Then
                CPSelectedInterv(Kount) = .CheckBox10.CheckState
                CPObjNo(Kount) = .Text10.Text
            ElseIf x = 10 Then
                CPSelectedInterv(Kount) = .CheckBox11.CheckState
                CPObjNo(Kount) = .Text11.Text
            ElseIf x = 11 Then
                CPSelectedInterv(Kount) = .CheckBox12.CheckState
                CPObjNo(Kount) = .Text12.Text
            ElseIf x = 12 Then
                CPSelectedInterv(Kount) = .CheckBox13.CheckState
                CPObjNo(Kount) = .Text13.Text
            ElseIf x = 13 Then
                CPSelectedInterv(Kount) = .CheckBox14.CheckState
                CPObjNo(Kount) = .Text14.Text
            ElseIf x = 14 Then
                CPSelectedInterv(Kount) = .CheckBox15.CheckState
                CPObjNo(Kount) = .Text15.Text
            ElseIf x = 15 Then
                CPSelectedInterv(Kount) = .CheckBox16.CheckState
                CPObjNo(Kount) = .Text16.Text
            ElseIf x = 16 Then
                CPSelectedInterv(Kount) = .CheckBox17.CheckState
                CPObjNo(Kount) = .Text17.Text
            ElseIf x = 17 Then
                CPSelectedInterv(Kount) = .CheckBox18.CheckState
                CPObjNo(Kount) = .Text18.Text
            ElseIf x = 18 Then
                CPSelectedInterv(Kount) = .CheckBox19.CheckState
                CPObjNo(Kount) = .Text19.Text
            ElseIf x = 19 Then
                CPSelectedInterv(Kount) = .CheckBox20.CheckState
                CPObjNo(Kount) = .Text20.Text
            End If 'choices of x
        End With 'NCareObjForm

    End Sub
    Friend Sub ActionOn_btnOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With NCareObjForm
            rStartDate = .StartDate.Value
            rEndDate = .EndDate.Value
            Dim z As Integer
            Dim y As Integer = ((CurrPageNo - 1) * 20) '+ 1
            If y + 19 > IntervCount + 1 Then
                For z = y To IntervCount
                    UpdateCPselectRays(z)
                Next
            Else
                For z = y To y + 19
                    UpdateCPselectRays(z)
                Next
            End If
            Dim ContinuExit As Boolean = True
            For z = 0 To LinkTypeRay.GetUpperBound(0) 'alen(NursingCarePlanForm.interventionray, 1)
                If CPSelectedInterv(z) Then
                    If (LinkTypeRay(z) = "SO" Or LinkTypeRay(z) = "TO") And "" = Trim(CPObjNo(z)) Then
                        Dim msg As String = "You have selected a Training/Service objective to be applied to " + openfirst.Trim + " without supplying an OBJNO for that objective.  "
                        msg = msg + "Please supply an OBJNO for this and all Training/Service Objectives checked"
                        MsgBox(msg, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                        ContinuExit = False
                        HoldPos = z
                        Exit For
                    End If
                End If
            Next
            If ContinuExit Then
                .Close()
            Else
                CurrPageNo = Math.Ceiling(z / 20)
                y = ((CurrPageNo - 1) * 20) + 1
                If IntervCount > y + 19 Then
                    For z = y To y + 19
                        PopulateCheckBox(z)
                    Next
                Else
                    For z = y To IntervCount
                        PopulateCheckBox(z)
                    Next
                End If
                If HoldPos Mod 20 = 1 Then 'mod(holdpos,10) = 1
                    .Text1.Focus()
                ElseIf HoldPos Mod 20 = 2 Then
                    .Text2.Focus()
                ElseIf HoldPos Mod 20 = 3 Then
                    .Text3.Focus()
                ElseIf HoldPos Mod 20 = 4 Then
                    .Text4.Focus()
                ElseIf HoldPos Mod 20 = 5 Then
                    .Text5.Focus()
                ElseIf HoldPos Mod 20 = 6 Then
                    .Text6.Focus()
                ElseIf HoldPos Mod 20 = 7 Then
                    .Text7.Focus()
                ElseIf HoldPos Mod 20 = 8 Then
                    .Text8.Focus()
                ElseIf HoldPos Mod 20 = 9 Then
                    .Text9.Focus()
                ElseIf HoldPos Mod 20 = 10 Then
                    .Text10.Focus()
                ElseIf HoldPos Mod 20 = 11 Then 'mod(holdpos,10) = 1
                    .Text11.Focus()
                ElseIf HoldPos Mod 20 = 12 Then
                    .Text12.Focus()
                ElseIf HoldPos Mod 20 = 13 Then
                    .Text13.Focus()
                ElseIf HoldPos Mod 20 = 14 Then
                    .Text14.Focus()
                ElseIf HoldPos Mod 20 = 15 Then
                    .Text15.Focus()
                ElseIf HoldPos Mod 20 = 16 Then
                    .Text16.Focus()
                ElseIf HoldPos Mod 20 = 17 Then
                    .Text17.Focus()
                ElseIf HoldPos Mod 20 = 18 Then
                    .Text18.Focus()
                ElseIf HoldPos Mod 20 = 19 Then
                    .Text19.Focus()
                ElseIf HoldPos Mod 20 = 0 Then
                    .Text20.Focus()
                End If
            End If
        End With 'NCareObjForm

    End Sub 'ActionOn_btnOK_Click

    Friend Sub ActionOn_btnNext_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim y As Integer = ((CurrPageNo - 1) * 20) + 1
        Dim z As Integer
        For z = y To y + 19
            UpdateCPselectRays(z)
        Next
        CurrPageNo = CurrPageNo + 1

        With NCareObjForm
            If CurrPageNo > 1 Then
                .btnPrev.Visible = True
                .btnPrev.Enabled = True
            End If
            If CurrPageNo = NbrOfPages Then
                .btnNext.Enabled = False
            End If
        End With 'NCareObjForm

        HideCheckBoxes()
        y = ((CurrPageNo - 1) * 20) + 1
        If IntervCount > y + 19 Then
            For z = y To y + 19
                PopulateCheckBox(z)
            Next
        Else
            For z = y To IntervCount
                PopulateCheckBox(z)
            Next
        End If

    End Sub 'ActionOn_btnNext_Click

    Friend Sub ActionOn_btnPrev_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim y, z As Integer
        y = ((CurrPageNo - 1) * 20) + 1
        If y + 19 > IntervCount Then
            For z = y To IntervCount
                UpdateCPselectRays(z)
            Next
        Else
            For z = y To y + 19
                UpdateCPselectRays(z)
            Next
        End If
        CurrPageNo = CurrPageNo - 1
        If CurrPageNo = 1 Then
            NCareObjForm.btnPrev.Enabled = False
        End If
        If CurrPageNo < NbrOfPages Then
            NCareObjForm.btnNext.Enabled = True
        End If
        HideCheckBoxes()
        y = ((CurrPageNo - 1) * 20) + 1
        If IntervCount > y + 19 Then
            For z = y To y + 19
                PopulateCheckBox(z)
            Next
        Else
            For z = y To IntervCount
                PopulateCheckBox(z)
            Next
        End If

    End Sub 'ActionOn_btnPrev_Click

    Private Function CheckDupObjNo(ByRef SlotNo As Integer) As Boolean
        Dim NoDupObj As Boolean = True
        Dim z, IntervDex, StartDex As Integer
        If CurrPageNo = 1 Then
            IntervDex = 0
            StartDex = 0
        Else
            IntervDex = ((CurrPageNo - 1) * 20) '+ 1
            StartDex = ((CurrPageNo - 1) * 20) '+ 1
        End If
        Dim TextBoxValue As String = ""
        If "TO" = LinkTypeRay(IntervDex) _
        Or "SO" = LinkTypeRay(IntervDex) Then
            With NCareObjForm
                If SlotNo = 1 Then
                    TextBoxValue = .Text1.Text.Trim
                ElseIf SlotNo = 2 Then
                    TextBoxValue = .Text2.Text.Trim
                ElseIf SlotNo = 3 Then
                    TextBoxValue = .Text3.Text.Trim
                ElseIf SlotNo = 4 Then
                    TextBoxValue = .Text4.Text.Trim
                ElseIf SlotNo = 5 Then
                    TextBoxValue = .Text5.Text.Trim
                ElseIf SlotNo = 6 Then
                    TextBoxValue = .Text6.Text.Trim
                ElseIf SlotNo = 7 Then
                    TextBoxValue = .Text7.Text.Trim
                ElseIf SlotNo = 8 Then
                    TextBoxValue = .Text8.Text.Trim
                ElseIf SlotNo = 9 Then
                    TextBoxValue = .Text9.Text.Trim
                ElseIf SlotNo = 10 Then
                    TextBoxValue = .Text10.Text.Trim
                ElseIf SlotNo = 11 Then
                    TextBoxValue = .Text11.Text.Trim
                ElseIf SlotNo = 12 Then
                    TextBoxValue = .Text12.Text.Trim
                ElseIf SlotNo = 13 Then
                    TextBoxValue = .Text13.Text.Trim
                ElseIf SlotNo = 14 Then
                    TextBoxValue = .Text14.Text.Trim
                ElseIf SlotNo = 15 Then
                    TextBoxValue = .Text15.Text.Trim
                ElseIf SlotNo = 16 Then
                    TextBoxValue = .Text16.Text.Trim
                ElseIf SlotNo = 17 Then
                    TextBoxValue = .Text17.Text.Trim
                ElseIf SlotNo = 18 Then
                    TextBoxValue = .Text18.Text.Trim
                ElseIf SlotNo = 19 Then
                    TextBoxValue = .Text19.Text.Trim
                ElseIf SlotNo = 20 Then
                    TextBoxValue = .Text20.Text.Trim
                End If
                If "TO" = LinkTypeRay(IntervDex) Then
                    For z = 0 To AllObj.GetUpperBound(0)
                        If AllObj(z).ObjNo.Trim = TextBoxValue Then
                            NoDupObj = False
                            Exit For
                        End If
                    Next
                Else
                    If "SO" = LinkTypeRay(IntervDex) Then
                        For z = 0 To NursingCarePlanForm.allservobj.getupperbound(0)
                            If SObjNo(z).Trim = TextBoxValue Then
                                NoDupObj = False
                                Exit For
                            End If
                        Next
                    End If
                End If
                If NoDupObj Then
                    For z = 1 To CPObjNo.GetUpperBound(0) 'alen(NursingCarePlanForm.cpobjno, 1)
                        If z <> IntervDex Then
                            If "TO" = LinkTypeRay(z) _
                            Or "SO" = LinkTypeRay(z) Then
                                If TextBoxValue.ToUpper.Trim = CPObjNo(z).ToUpper.Trim Then
                                    NoDupObj = False
                                    Exit For
                                End If
                            End If
                        End If
                    Next
                End If
                If NoDupObj Then
                    ' Check ObjNo values on the 20 currently presented on the screen against the current text box
                    If SlotNo <> 1 AndAlso TextBoxValue.ToUpper.Trim = .Text1.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 2 AndAlso TextBoxValue.ToUpper.Trim = .Text2.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 3 AndAlso TextBoxValue.ToUpper.Trim = .Text3.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 4 AndAlso TextBoxValue.ToUpper.Trim = .Text4.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 5 AndAlso TextBoxValue.ToUpper.Trim = .Text5.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 6 AndAlso TextBoxValue.ToUpper.Trim = .Text6.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 7 AndAlso TextBoxValue.ToUpper.Trim = .Text7.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 8 AndAlso TextBoxValue.ToUpper.Trim = .Text8.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 9 AndAlso TextBoxValue.ToUpper.Trim = .Text9.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 10 AndAlso TextBoxValue.ToUpper.Trim = .Text10.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 11 AndAlso TextBoxValue.ToUpper.Trim = .Text11.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 12 AndAlso TextBoxValue.ToUpper.Trim = .Text12.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 13 AndAlso TextBoxValue.ToUpper.Trim = .Text13.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 14 AndAlso TextBoxValue.ToUpper.Trim = .Text14.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 15 AndAlso TextBoxValue.ToUpper.Trim = .Text15.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 16 AndAlso TextBoxValue.ToUpper.Trim = .Text16.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 17 AndAlso TextBoxValue.ToUpper.Trim = .Text17.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 18 AndAlso TextBoxValue.ToUpper.Trim = .Text18.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 19 AndAlso TextBoxValue.ToUpper.Trim = .Text19.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If
                    If SlotNo <> 20 AndAlso TextBoxValue.ToUpper.Trim = .Text20.Text.ToUpper.Trim Then
                        NoDupObj = False
                    End If

                    'For z = StartDex To StartDex + 19
                    '    Dim checkthis As Boolean = True
                    '    If z = 0 Then
                    '        checkthis = .CheckBox1.Visible
                    '    ElseIf z = 1 Then
                    '        checkthis = .CheckBox2.Visible
                    '    ElseIf z = 2 Then
                    '        checkthis = .CheckBox3.Visible
                    '    ElseIf z = 3 Then
                    '        checkthis = .CheckBox4.Visible
                    '    ElseIf z = 4 Then
                    '        checkthis = .CheckBox5.Visible
                    '    ElseIf z = 5 Then
                    '        checkthis = .CheckBox6.Visible
                    '    ElseIf z = 6 Then
                    '        checkthis = .CheckBox7.Visible
                    '    ElseIf z = 7 Then
                    '        checkthis = .CheckBox8.Visible
                    '    ElseIf z = 8 Then
                    '        checkthis = .CheckBox9.Visible
                    '    ElseIf z = 9 Then
                    '        checkthis = .CheckBox10.Visible
                    '    ElseIf z = 10 Then
                    '        checkthis = .CheckBox11.Visible
                    '    ElseIf z = 11 Then
                    '        checkthis = .CheckBox12.Visible
                    '    ElseIf z = 12 Then
                    '        checkthis = .CheckBox13.Visible
                    '    ElseIf z = 13 Then
                    '        checkthis = .CheckBox14.Visible
                    '    ElseIf z = 14 Then
                    '        checkthis = .CheckBox15.Visible
                    '    ElseIf z = 15 Then
                    '        checkthis = .CheckBox16.Visible
                    '    ElseIf z = 16 Then
                    '        checkthis = .CheckBox17.Visible
                    '    ElseIf z = 17 Then
                    '        checkthis = .CheckBox18.Visible
                    '    ElseIf z = 18 Then
                    '        checkthis = .CheckBox19.Visible
                    '    ElseIf z = 19 Then
                    '        checkthis = .CheckBox20.Visible
                    '    End If
                    '    If z <> SlotNo Then 'checkthis Then
                    '        If "TO" = LinkTypeRay(z) _
                    '        Or "SO" = LinkTypeRay(z) Then

                    '            If StartDex Mod 20 = 2 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text2.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 3 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text3.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 4 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text4.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 5 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text5.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 6 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text6.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 7 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text7.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 8 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text8.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 9 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text9.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 10 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text10.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 11 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text11.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 12 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text12.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 13 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text13.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 14 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text14.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 15 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text15.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 16 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text16.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 17 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text17.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 18 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text18.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 19 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text19.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            ElseIf StartDex Mod 20 = 0 Then
                    '                If .Text1.Text.ToUpper.Trim = .Text20.Text.ToUpper.Trim Then
                    '                    NoDupObj = False
                    '                End If
                    '            End If
                    '        End If
                    '    End If
                    'Next
                End If
            End With 'NCareObjForm
        End If
        Return NoDupObj
    End Function

    Friend Sub ActionOnText1_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(1)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            'Me.Text1.Invalidate()
            NCareObjForm.Text1.Focus()
        End If

    End Sub 'ActionOnText1_Validating

    Friend Sub ActionOnText2_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(2)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            'Me.Text2.Invalidate()
            NCareObjForm.Text2.Focus()
        End If

    End Sub 'ActionOnText2_Validating

    Friend Sub ActionOnText3_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(3)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text3.Invalidate()
        End If

    End Sub 'ActionOnText3_Validating

    Friend Sub ActionOnText4_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(4)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text4.Invalidate()
        End If

    End Sub 'ActionOnText4_Validating

    Friend Sub ActionOnText5_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(5)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text5.Invalidate()
        End If

    End Sub 'ActionOnText5_Validating

    Friend Sub ActionOnText6_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(6)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text6.Invalidate()
        End If

    End Sub 'ActionOnText6_Validating

    Friend Sub ActionOnText7_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(7)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text7.Invalidate()
        End If

    End Sub 'ActionOnText7_Validating

    Friend Sub ActionOnText8_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(8)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text8.Invalidate()
        End If

    End Sub 'ActionOnText8_Validating

    Friend Sub ActionOnText9_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(9)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text9.Invalidate()
        End If

    End Sub 'ActionOnText9_Validating

    Friend Sub ActionOnText10_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(10)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text10.Invalidate()
        End If

    End Sub 'ActionOnText10_Validating

    Friend Sub ActionOnText11_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(11)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text11.Invalidate()
        End If

    End Sub 'ActionOnText11_Validating

    Friend Sub ActionOnText12_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(12)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text12.Invalidate()
        End If

    End Sub 'ActionOnText12_Validating

    Friend Sub ActionOnText13_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(13)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text13.Invalidate()
        End If

    End Sub 'ActionOnText13_Validating

    Friend Sub ActionOnText14_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(14)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text14.Invalidate()
        End If

    End Sub 'ActionOnText14_Validating

    Friend Sub ActionOnText15_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(15)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text15.Invalidate()
        End If

    End Sub 'ActionOnText15_Validating

    Friend Sub ActionOnText16_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(16)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text16.Invalidate()
        End If

    End Sub 'ActionOnText16_Validating

    Friend Sub ActionOnText17_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(17)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text17.Invalidate()
        End If

    End Sub 'ActionOnText17_Validating

    Friend Sub ActionOnText18_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(18)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text18.Invalidate()
        End If

    End Sub 'ActionOnText18_Validating

    Friend Sub ActionOnText19_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(19)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text19.Invalidate()
        End If

    End Sub 'ActionOnText19_Validating

    Friend Sub ActionOnText20_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim NotDupObj As Boolean = True
        NotDupObj = CheckDupObjNo(20)
        If Not NotDupObj Then
            MsgBox(DupObjMsg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, DupObjTitle)
            NCareObjForm.Text20.Invalidate()
        End If

    End Sub 'ActionOnText20_Validating

End Class
