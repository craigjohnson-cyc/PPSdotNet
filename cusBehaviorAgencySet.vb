Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorAgencySet

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oAgencySettings As cntAgencySet

    'Data Adapters
    Friend daSysInfo As New OdbcDataAdapter

    'Data Sets
    Friend dsSysInfo As New DataSet

    'Connections
    Private SysInfoConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private SysInfoCmd As OdbcCommand
    Private SysInfoInsertCmd As OdbcCommand
    Private SysInfoUpdateCommand As OdbcCommand
    Private SysInfoDeleteCommand As OdbcCommand

    'ODBC Transactions
    Private SysInfoTrans As OdbcTransaction

    'Transaction Flags
    Private SysInfoTransCommitted As Boolean

    Private FirstTime As Boolean = True
    Friend inedit As Boolean
    Friend CanInsertSysInfo, CanEditSysInfo, CanDeleteSysInfo As Boolean
    Friend CurrCustomCode As String = ""
    Friend DateForm(5) As String
    Friend AfterISP(2) As String
    Friend DateFormatTable As New DataTable
    Friend AfterISPTable As New DataTable
    Private InInit As Boolean = True
    Private Canceling As Boolean = True

    Friend Sub ActionOnAgencySet_Load(ByRef oCtrl As cntAgencySet, ByRef oForm As PPSDotNet.Form1)

        oAgencySettings = oCtrl
        oMainForm = oForm

        If FirstTime Then
            FirstTime = False
            ' Bind the various container controls 
            ' to procedures of this class
            '------------------------------------
            PerformLogicBindings()

            GetAgencyData()
            FormatContainer()
        Else
            StartSysInfoTransaction()
        End If

        InInit = False
    End Sub 'ActionOnAgencySet_Load

    Private Sub FormatContainer()
        With oAgencySettings

            .Visible = False
            SysInfoTransCommitted = True

            '        Me.Text1.DataBindings.Add("Text", dsSysInfoelements, "SysInfoelements.objno") '  0. objno,
            .HTextBox11.DataBindings.Add("Text", dsSysInfo, "SysInfo.adultguard") '  0.adultguard
            .CheckBox9.DataBindings.Add("Checked", dsSysInfo, "SysInfo.advansecur") '  1.advansecur 
            '  2.agencycode 
            .agency_name_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.agencyname") '  3.agencyname
            .CheckBox2.DataBindings.Add("Checked", dsSysInfo, "SysInfo.allmonth") '  4.allmonth 
            .altcli_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.altcliname") '  5.altcliname   
            .CheckBox10.DataBindings.Add("Checked", dsSysInfo, "SysInfo.baseinnote") '  6.baseinnote 
            .agency_bgpic_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.bgpic") '  7.bgpic                                              
            '  8.billobject 
            '  9.bl_allow 
            ' 10.bl_map 
            .CheckBox11.DataBindings.Add("Checked", dsSysInfo, "SysInfo.blocksign") ' 11.blocksign 
            ' 12.canblast 
            ' 13.catgry_key 
            ' 14.chkoradv 
            ' 15.corp_path                                                                                                                        
            .NumericUpDown2.DataBindings.Add("Value", dsSysInfo, "SysInfo.cr_overdue") ' 16.cr_overdue  
            .CheckBox3.DataBindings.Add("Checked", dsSysInfo, "SysInfo.dailygraf") ' 17.dailygraf 
            .date_form_Combo.DataBindings.Add("Text", dsSysInfo, "SysInfo.dateformat") ' 18.dateformat                     
            ' 19.demouser1            
            ' 20.demouser2            
            ' 21.demouser3            
            ' 22.dosesshist 
            ' 23.domain_key 
            ' 24.enablegwiz 
            .HTextBox1.DataBindings.Add("Text", dsSysInfo, "SysInfo.epochyear") ' 25.epochyear   
            ' 26.exename                                            
            ' 27.fourdigtyr 
            ' 28.from_psite                                                                                                                                                                                               
            ' 29.goalib_key 
            .goalnm_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.goalsnm") ' 30.goalsnm
            ' 31.group_key 
            .HTextBox10.DataBindings.Add("Text", dsSysInfo, "SysInfo.guardiannm") ' 32.guardiannm      
            ' 33.hds_compat 
            ' 34.importer 
            .NumericUpDown15.DataBindings.Add("Value", dsSysInfo, "SysInfo.inactivity") ' 35.inactivity 
            ' 36.is_both 
            ' 37.is_corp 
            ' 38.iwill      
            .NumericUpDown4.DataBindings.Add("Value", dsSysInfo, "SysInfo.keepactv") ' 39.keepactv    
            .NumericUpDown5.DataBindings.Add("Value", dsSysInfo, "SysInfo.keepai") ' 40.keepai      
            .CheckBox12.DataBindings.Add("Checked", dsSysInfo, "SysInfo.keepassess") ' 41.keepassess 
            ' 42.keepbillin  
            .NumericUpDown10.DataBindings.Add("Value", dsSysInfo, "SysInfo.keepelog") ' 43.keepelog    
            .NumericUpDown9.DataBindings.Add("Value", dsSysInfo, "SysInfo.keephist") ' 44.keephist    
            .NumericUpDown8.DataBindings.Add("Value", dsSysInfo, "SysInfo.keepnotes") ' 45.keepnotes   
            .NumericUpDown7.DataBindings.Add("Value", dsSysInfo, "SysInfo.keeprevs") ' 46.keeprevs    
            .NumericUpDown6.DataBindings.Add("Value", dsSysInfo, "SysInfo.keepserv") ' 47.keepserv    
            .NumericUpDown12.DataBindings.Add("Value", dsSysInfo, "SysInfo.keepsess") ' 48.keepsess    
            .NumericUpDown11.DataBindings.Add("Value", dsSysInfo, "SysInfo.keepstac") ' 49.keepstac    
            .CheckBox8.DataBindings.Add("Checked", dsSysInfo, "SysInfo.keep_open") ' 50.keep_open 
            .CheckBox6.DataBindings.Add("Checked", dsSysInfo, "SysInfo.lastdaymon") ' 51.lastdaymon 
            ' 52.lasticheck                                             
            ' 53.lastpurge                                              
            ' 54.lastsnapdr  
            ' 55.lastsnapdt                                             
            ' 56.librar_key 
            ' 57.longdates 
            .after_isp_Combo.DataBindings.Add("Text", dsSysInfo, "SysInfo.makefolder") ' 58.makefolder                     
            .NumericUpDown16.DataBindings.Add("Value", dsSysInfo, "SysInfo.minpasslen") ' 59.minpasslen 
            .NumericUpDown3.DataBindings.Add("Value", dsSysInfo, "SysInfo.monsnoprog") ' 60.monsnoprog  
            .CheckBox13.DataBindings.Add("Checked", dsSysInfo, "SysInfo.multikeyok") ' 61.multikeyok 
            .CheckBox14.DataBindings.Add("Checked", dsSysInfo, "SysInfo.nobehavior") ' 62.nobehavior 
            .CheckBox1.DataBindings.Add("Checked", dsSysInfo, "SysInfo.nobkg") ' 63.nobkg 
            .CheckBox22.DataBindings.Add("Checked", dsSysInfo, "SysInfo.noclient") ' 64.noclient 
            .CheckBox16.DataBindings.Add("Checked", dsSysInfo, "SysInfo.nonaminuse") ' 65.nonaminuse 
            .CheckBox7.DataBindings.Add("Checked", dsSysInfo, "SysInfo.norollfwd") ' 66.norollfwd 
            .CheckBox4.DataBindings.Add("Checked", dsSysInfo, "SysInfo.notetext") ' 67.notetext 
            .objnm_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.objname") ' 68.objname              
            .CheckBox5.DataBindings.Add("Checked", dsSysInfo, "SysInfo.oneapage") ' 69.oneapage 
            .CheckBox17.DataBindings.Add("Checked", dsSysInfo, "SysInfo.pagefactor") ' 70.pagefactor 
            ' 71.permision2                                                                                                                   
            ' 72.permission                                                                                                                   
            ' 73.plan_key 
            .NumericUpDown1.DataBindings.Add("Value", dsSysInfo, "SysInfo.pn_overdue") ' 74.pn_overdue  
            .progplannm_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.progplannm") ' 75.progplannm           
            ' 76.progrm_key 
            ' 77.prompt_e1       
            ' 78.prompt_e2       
            ' 79.prompt_e3       
            .provnm_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.providernm") ' 80.providernm
            ' 81.p_banner 
            ' 82.p_name1    
            ' 83.p_name2  
            ' 84.p_name3  
            ' 85.p_name4  
            ' 86.p_name5  
            ' 87.p_name6  
            ' 88.recordbehv                                                                                                                                                                                                                                                       
            ' 89.remoteno                                              
            .revnm_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.reviewernm") ' 90.reviewernm   
            ' 91.reviewtyps                                                                                                                                                                                                                                                       
            ' 92.revprefixs                                                                                                                                                                                                                                                       
            ' 93.scalable1 
            ' 94.scales_key 
            ' 95.send_pdocs 
            ' 96.send_pics 
            ' 97.send_rdocs 
            .servnm_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.servoname") ' 98.servoname               
            ' 99.site     
            '100.snapfreq                                                 
            '101.snapmnthly 
            '102.snaprotate 
            '103.snapyearly 
            '104.staffuser1 
            '105.staffuser2 
            '106.staffuser3 
            '107.staff_key 
            '108.stepdates 
            '109.stepercent 
            '110.stepname             
            '111.stopicheck 
            .NumericUpDown13.DataBindings.Add("Value", dsSysInfo, "SysInfo.strennum") '112.strennum    
            '113.targetgoal 
            '114.timeout                                               
            .trainnm_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.trainname") '115.trainname          
            '116.ugly 
            '117.version 
            .vision1_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.visioname1") '118.visioname1           
            .vision2_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.visioname2") '119.visioname2           
            .vision3_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.visioname3") '120.visioname3           
            .vision4_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.visioname4") '121.visioname4           
            .vision5_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.visioname5") '122.visioname5           
            .vision6_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.visioname6") '123.visioname6           
            .vision7_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.visioname7") '124.visioname7           
            .vision8_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.visioname8") '125.visioname8           
            .NumericUpDown14.DataBindings.Add("Value", dsSysInfo, "SysInfo.weaknum") '126.weaknum     
            .HTextBox3.DataBindings.Add("Text", dsSysInfo, "SysInfo.wppath") '127.wppath                                                                                                                           
            .xname_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.xcasemannm") '128.xcasemannm                
            .yplan1_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.yourplan1") '129.yourplan1
            .yplan2_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.yourplan2") '130.yourplan2
            .yplan3_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.yourplan3") '131.yourplan3
            .yplan4_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.yourplan4") '132.yourplan4
            .yplan5_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.yourplan5") '133.yourplan5
            '134.timestamp_column   
            '135.sysinfo_key 
            '136.obj_author 
            '137.prefer_wp 
            .CheckBox15.DataBindings.Add("Checked", dsSysInfo, "SysInfo.nodupobj") '138.nodupobj 
            '139.subagencyname                                           
            .agency_customcode_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.customcode") '140.customcode 
            CurrCustomCode = dsSysInfo.Tables("SysInfo").Rows(0)(140)
            .HTextBox8.DataBindings.Add("Text", dsSysInfo, "SysInfo.clikinprom") '141.clikinprom                               
            '142.nodupobjno 
            .CheckBox23.DataBindings.Add("Checked", dsSysInfo, "SysInfo.requsernam") '143.requsernam 
            .CheckBox21.DataBindings.Add("Checked", dsSysInfo, "SysInfo.usecriteri") '144.USECRITERI 
            '145.helpfile                                                                                                                                                                                                                                                         
            '146.xsltemplat                                                                                                                                                                                                                                                       
            '147.careplantitle                                      
            '148.permissage                                             
            '149.patchlog                                                                                                                                                                                                                                                         
            '150.criteriaprint 
            .agency_addr1_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.agencyadr1") '151.agencyadr1                          
            .agency_addr2_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.agencyadr2") '152.agencyadr2                          
            .agency_city_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.agencycity") '153.agencycity           
            .agency_state_combo.DataBindings.Add("Text", dsSysInfo, "SysInfo.agencystate") '154.agencystate     
            .agency_zip_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.agencyzip") '155.agencyzip  
            .agency_phone_textbox.DataBindings.Add("Text", dsSysInfo, "SysInfo.agencybphone") '156.agencybphone         
            .CheckBox20.DataBindings.Add("Checked", dsSysInfo, "SysInfo.usecensus") '157.usecensus 
            '158.provmedicaidid 
            '159.provmedicareid 
            '160.provvendorid 
            '161.provEIN    
            '162.provNPI
            If dsSysInfo.Tables("SysInfo").Rows(0)(137) Then
                .CheckBox18.CheckState = CheckState.Unchecked
                .CheckBox19.CheckState = CheckState.Checked
            Else
                .CheckBox18.CheckState = CheckState.Checked
                .CheckBox19.CheckState = CheckState.Unchecked
            End If
            ' 38.iwill      
            If dsSysInfo.Tables("Sysinfo").Rows(0)(38) = "First Name" Then
                .RadioButton1.Checked = False
                .RadioButton2.Checked = True
            Else
                .RadioButton1.Checked = True
                .RadioButton2.Checked = False
            End If
            '129.yourplan1                                                                      
            '130.yourplan2                                                                      
            '131.yourplan3                                                                      
            '132.yourplan4                                                                      
            '133.yourplan5                                                                      
            If "" = dsSysInfo.Tables("SysInfo").Rows(0)(129).trim Then 'Trim(myourplan1) Then
                dsSysInfo.Tables("SysInfo").Rows(0)(129) = "I do not plan on making any changes in this " + IIf("" = ReferToObj.Trim, "objective", ReferToObj.Trim.ToLower) + " at this time.  "
                '.yplan1_textbox.Text = dsSysInfo.Tables("SysInfo").Rows(0)(129)
            End If
            If "" = dsSysInfo.Tables("SysInfo").Rows(0)(130).trim Then 'Trim(myourplan2) Then
                dsSysInfo.Tables("SysInfo").Rows(0)(130) = "I plan to talk to the " + ReferToQMRP.Trim + ", (First Last) about possible changes.  "
                '.yplan2_textbox.Text = dsSysInfo.Tables("SysInfo").Rows(0)(130)
            End If
            If "" = dsSysInfo.Tables("SysInfo").Rows(0)(131) Then 'Trim(myourplan3) Then
                dsSysInfo.Tables("SysInfo").Rows(0)(131) = "I plan to change the " + IIf("" = ReferToObj.Trim, "objective", ReferToObj.Trim.ToLower) + " strategy this period.  "
                .yplan3_textbox.Text = dsSysInfo.Tables("SysInfo").Rows(0)(131)
            End If
            If "" = dsSysInfo.Tables("SysInfo").Rows(0)(132) Then 'Trim(myourplan4) Then
                dsSysInfo.Tables("SysInfo").Rows(0)(132) = "I plan to monitor this " + IIf("" = ReferToObj.Trim, "objective", ReferToObj.Trim.ToLower) + " closely this period.  "
                '.yplan4_textbox.Text = dsSysInfo.Tables("SysInfo").Rows(0)(132)
            End If
            ' 18.dateformat                     
            DateForm(0) = "AMERICAN MM/DD/YYYY"
            DateForm(1) = "BRITISH  DD/MM/YYYY"
            DateForm(2) = "ANSI     YYYY.MM.DD"
            DateForm(3) = "GERMAN   DD.MM.YYYY"
            DateForm(4) = "ITALIAN  DD-MM-YYYY"
            DateForm(5) = dsSysInfo.Tables("SysInfo").Rows(0)(18).trim
            DateFormatTable.Columns.Add("DateFormat")
            Dim r As Integer
            For r = 0 To DateForm.GetUpperBound(0)
                DateFormatTable.Rows.Add(New Object() {DateForm(r)})
            Next
            .date_form_Combo.DataSource = DateFormatTable
            .date_form_Combo.DisplayMember = "DateFormat"
            .date_form_Combo.ValueMember = "DateFormat"

            If "" = dsSysInfo.Tables("SysInfo").Rows(0)(18).trim Then
                '.pageframe1.page1.date_form_Combo.displayvalue=.dateform[1]
                '.pageframe1.page1.date_form_Combo.value=.dateform[1]
                .date_form_Combo.SelectedIndex = 0
            Else
                Dim j As Integer
                For j = 0 To 5
                    If dsSysInfo.Tables("SysInfo").Rows(0)(18).trim = DateForm(j) Then
                        '.pageframe1.page1.date_form_Combo.displayvalue=.dateform[j]
                        '.pageframe1.page1.date_form_Combo.value=.dateform[j]
                        .date_form_Combo.SelectedIndex = j
                    End If
                Next
            End If
            AfterISP(0) = "Always make next year's folder"
            AfterISP(1) = "Never make next year's folder"
            AfterISP(2) = "Ask whether to make folder"
            AfterISPTable.Columns.Add("AfterISP")
            For r = 0 To AfterISP.GetUpperBound(0)
                AfterISPTable.Rows.Add(New Object() {AfterISP(r)})
            Next
            .after_isp_Combo.DataSource = AfterISPTable
            .after_isp_Combo.DisplayMember = "AfterISP"
            .after_isp_Combo.ValueMember = "AfterISP"
            ' 58.makefolder
            If "Y" = dsSysInfo.Tables("SysInfo").Rows(0)(58).trim Then
                dsSysInfo.Tables("SysInfo").Rows(0)(58) = AfterISP(0) '.dataray[1,33]=.afterisp[1,1]
                '.pageframe1.page1.after_isp_Combo.displayvalue=.afterisp[1,1]
                '.pageframe1.page1.after_isp_Combo.value=.afterisp[1,1]
                .after_isp_Combo.SelectedIndex = 0
            ElseIf "N" = dsSysInfo.Tables("SysInfo").Rows(0)(58).trim Then
                dsSysInfo.Tables("SysInfo").Rows(0)(58) = AfterISP(1) '.dataray[1,33]=.afterisp[2,1]
                '.pageframe1.page1.after_isp_Combo.displayvalue=.afterisp[2,1]
                '.pageframe1.page1.after_isp_Combo.value=.afterisp[2,1]
                .after_isp_Combo.SelectedIndex = 1
            ElseIf "?" = dsSysInfo.Tables("SysInfo").Rows(0)(58).trim Then
                dsSysInfo.Tables("SysInfo").Rows(0)(58) = AfterISP(2) '.dataray[1,33]=.afterisp[3,1]
                '.pageframe1.page1.after_isp_Combo.displayvalue=.afterisp[3,1]
                '.pageframe1.page1.after_isp_Combo.value=.afterisp[3,1]
                .after_isp_Combo.SelectedIndex = 2
            End If
            Dim cap, capt, capt2 As String
            cap = mkplural(ReferToCli)
            capt = " Reviews overdue after"
            capt2 = " Reviews due after"
            .Label10.Text = cap + capt
            .Label12.Text = cap + capt2
            ' 25.epochyear   
            .HTextBox2.Text = dsSysInfo.Tables("SysInfo").Rows(0)(25) + 99 '.second_two_digit_yrs_textbox.value=this.dataray[1,41]+99



        End With 'oAgencySettings

    End Sub

    Private Sub StartSysInfoTransaction()
        GetSysInfoconnection()
        SysInfoTrans = SysInfoConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        SysInfoCmd.Transaction = SysInfoTrans
        SysInfoTransCommitted = False
    End Sub
    Private Sub GetAgencyData()
        If SysInfoTransCommitted Then
            StartSysInfoTransaction()
        End If
        '  0.adultguard
        '  1.advansecur 
        '  2.agencycode 
        '  3.agencyname                                              
        '  4.allmonth 
        '  5.altcliname   
        '  6.baseinnote 
        '  7.bgpic                                              
        '  8.billobject 
        '  9.bl_allow 
        ' 10.bl_map 
        ' 11.blocksign 
        ' 12.canblast 
        ' 13.catgry_key 
        ' 14.chkoradv 
        ' 15.corp_path                                                                                                                        
        ' 16.cr_overdue  
        ' 17.dailygraf 
        ' 18.dateformat                     
        ' 19.demouser1            
        ' 20.demouser2            
        ' 21.demouser3            
        ' 22.dosesshist 
        ' 23.domain_key 
        ' 24.enablegwiz 
        ' 25.epochyear   
        ' 26.exename                                            
        ' 27.fourdigtyr 
        ' 28.from_psite                                                                                                                                                                                               
        ' 29.goalib_key 
        ' 30.goalsnm              
        ' 31.group_key 
        ' 32.guardiannm      
        ' 33.hds_compat 
        ' 34.importer 
        ' 35.inactivity 
        ' 36.is_both 
        ' 37.is_corp 
        ' 38.iwill      
        ' 39.keepactv    
        ' 40.keepai      
        ' 41.keepassess 
        ' 42.keepbillin  
        ' 43.keepelog    
        ' 44.keephist    
        ' 45.keepnotes   
        ' 46.keeprevs    
        ' 47.keepserv    
        ' 48.keepsess    
        ' 49.keepstac    
        ' 50.keep_open 
        ' 51.lastdaymon 
        ' 52.lasticheck                                             
        ' 53.lastpurge                                              
        ' 54.lastsnapdr  
        ' 55.lastsnapdt                                             
        ' 56.librar_key 
        ' 57.longdates 
        ' 58.makefolder                     
        ' 59.minpasslen 
        ' 60.monsnoprog  
        ' 61.multikeyok 
        ' 62.nobehavior 
        ' 63.nobkg 
        ' 64.noclient 
        ' 65.nonaminuse 
        ' 66.norollfwd 
        ' 67.notetext 
        ' 68.objname              
        ' 69.oneapage 
        ' 70.pagefactor 
        ' 71.permision2                                                                                                                   
        ' 72.permission                                                                                                                   
        ' 73.plan_key 
        ' 74.pn_overdue  
        ' 75.progplannm           
        ' 76.progrm_key 
        ' 77.prompt_e1       
        ' 78.prompt_e2       
        ' 79.prompt_e3       
        ' 80.providernm           
        ' 81.p_banner 
        ' 82.p_name1    
        ' 83.p_name2  
        ' 84.p_name3  
        ' 85.p_name4  
        ' 86.p_name5  
        ' 87.p_name6  
        ' 88.recordbehv                                                                                                                                                                                                                                                       
        ' 89.remoteno                                              
        ' 90.reviewernm   
        ' 91.reviewtyps                                                                                                                                                                                                                                                       
        ' 92.revprefixs                                                                                                                                                                                                                                                       
        ' 93.scalable1 
        ' 94.scales_key 
        ' 95.send_pdocs 
        ' 96.send_pics 
        ' 97.send_rdocs 
        ' 98.servoname               
        ' 99.site     
        '100.snapfreq                                                 
        '101.snapmnthly 
        '102.snaprotate 
        '103.snapyearly 
        '104.staffuser1 
        '105.staffuser2 
        '106.staffuser3 
        '107.staff_key 
        '108.stepdates 
        '109.stepercent 
        '110.stepname             
        '111.stopicheck 
        '112.strennum    
        '113.targetgoal 
        '114.timeout                                               
        '115.trainname          
        '116.ugly 
        '117.version 
        '118.visioname1           
        '119.visioname2           
        '120.visioname3           
        '121.visioname4           
        '122.visioname5           
        '123.visioname6           
        '124.visioname7           
        '125.visioname8           
        '126.weaknum     
        '127.wppath                                                                                                                           
        '128.xcasemannm                
        '129.yourplan1                                                                      
        '130.yourplan2                                                                      
        '131.yourplan3                                                                      
        '132.yourplan4                                                                      
        '133.yourplan5                                                                      
        '134.timestamp_column   
        '135.sysinfo_key 
        '136.obj_author 
        '137.prefer_wp 
        '138.nodupobj 
        '139.subagencyname                                           
        '140.customcode 
        '141.clikinprom                               
        '142.nodupobjno 
        '143.requsernam 
        '144.USECRITERI 
        '145.helpfile                                                                                                                                                                                                                                                         
        '146.xsltemplat                                                                                                                                                                                                                                                       
        '147.careplantitle                                      
        '148.permissage                                             
        '149.patchlog                                                                                                                                                                                                                                                         
        '150.criteriaprint 
        '151.agencyadr1                          
        '152.agencyadr2                          
        '153.agencycity           
        '154.agencystate     
        '155.agencyzip  
        '156.agencybphone         
        '157.usecensus 
        '158.provmedicaidid 
        '159.provmedicareid 
        '160.provvendorid 
        '161.provEIN    
        '162.provNPI

        Dim tq As String = "SELECT ADULTGUARD, ADVANSECUR, AGENCYCODE, AGENCYNAME, ALLMONTH, ALTCLINAME, BASEINNOTE, BGPIC, BILLOBJECT, BL_ALLOW, BL_MAP, BLOCKSIGN, CANBLAST, CATGRY_KEY, CHKORADV, CORP_PATH, CR_OVERDUE, DAILYGRAF, DATEFORMAT, DEMOUSER1, DEMOUSER2, DEMOUSER3, DOSESSHIST, DOMAIN_KEY, ENABLEGWIZ, EPOCHYEAR, EXENAME, FOURDIGTYR, FROM_PSITE, GOALIB_KEY, GOALSNM, GROUP_KEY, GUARDIANNM, HDS_COMPAT, IMPORTER, INACTIVITY, IS_BOTH, IS_CORP, IWILL, KEEPACTV, KEEPAI, KEEPASSESS, KEEPBILLIN, KEEPELOG, KEEPHIST, KEEPNOTES, KEEPREVS, KEEPSERV, KEEPSESS, KEEPSTAC, KEEP_OPEN, LASTDAYMON, LASTICHECK, LASTPURGE, LASTSNAPDR, LASTSNAPDT, LIBRAR_KEY, LONGDATES, MAKEFOLDER, MINPASSLEN, MONSNOPROG, MULTIKEYOK, NOBEHAVIOR, NOBKG, NOCLIENT, NONAMINUSE, NOROLLFWD, NOTETEXT, OBJNAME, ONEAPAGE, PAGEFACTOR, PERMISION2, PERMISSION, PLAN_KEY, PN_OVERDUE, PROGPLANNM, PROGRM_KEY, PROMPT_E1, PROMPT_E2, PROMPT_E3, PROVIDERNM, P_BANNER, P_NAME1, P_NAME2, P_NAME3, P_NAME4, P_NAME5, P_NAME6, RECORDBEHV, REMOTENO, REVIEWERNM, REVIEWTYPS, REVPREFIXS, SCALABLE1, SCALES_KEY, SEND_PDOCS, SEND_PICS, SEND_RDOCS, SERVONAME, Site, SNAPFREQ, SNAPMNTHLY, SNAPROTATE, SNAPYEARLY, STAFFUSER1, STAFFUSER2, STAFFUSER3, STAFF_KEY, STEPDATES, STEPERCENT, STEPNAME, STOPICHECK, STRENNUM, TARGETGOAL, TIMEOUT, TRAINNAME, UGLY, VERSION, VISIONAME1, VISIONAME2, VISIONAME3, VISIONAME4, VISIONAME5, VISIONAME6, VISIONAME7, VISIONAME8, WEAKNUM, WPPATH, XCASEMANNM, YOURPLAN1, YOURPLAN2, YOURPLAN3, YOURPLAN4, YOURPLAN5, TIMESTAMP_COLUMN, SYSINFO_KEY, OBJ_AUTHOR, prefer_wp, NODUPOBJ, SUBAGENCYNAME, CUSTOMCODE, CLIKINPROM, NODUPOBJNO, REQUSERNAM, USECRITERI, HELPFILE, XSLTEMPLAT, CAREPLANTITLE, PERMISSAGE, PATCHLOG, CRITERIAPRINT, AGENCYADR1, AGENCYADR2, AGENCYCITY, AGENCYSTATE, AGENCYZIP, AGENCYBPHONE, USECENSUS, PROVMEDICAIDID, PROVMEDICAREID, PROVVENDORID, PROVEIN, PROVNPI FROM SYSINFO"
        Try
            SysInfoCmd.CommandText = tq
            daSysInfo.SelectCommand = SysInfoCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daSysInfo)
            daSysInfo.Fill(dsSysInfo, "SysInfo")
            Try
                daSysInfo.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Error : Unable to build SysInfo Insert command " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
            End Try
            Try
                daSysInfo.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Error : Unable to build SysInfo Update command " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
            End Try
            Try
                daSysInfo.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Error : Unable to build SysInfo Delete command " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access SysInfo table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select SysInfo")
        End Try

    End Sub
    Private Function GetSysInfoconnection() As OdbcConnection
        Try
            SysInfoConnection.Open()
            SysInfoCmd = SysInfoConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return SysInfoConnection

    End Function

    Private Sub PerformLogicBindings()
        With oAgencySettings
            AddHandler .CheckBox18.CheckedChanged, AddressOf ActionOn_CheckBox18_CheckedChanged
            AddHandler .CheckBox19.CheckedChanged, AddressOf ActionOn_CheckBox19_CheckedChanged
            AddHandler .agency_customcode_textbox.TextChanged, AddressOf ActionOn_Agency_customcode_textbox_TextChanged
            AddHandler .HTextBox1.LostFocus, AddressOf ActionOn_HTextBox1_LostFocus
            AddHandler .HTextBox1.Validating, AddressOf ActionOn_HTextBox1_Validating
            AddHandler .HTextBox2.LostFocus, AddressOf ActionOn_HTextBox2_LostFocus
            AddHandler .HTextBox2.Validating, AddressOf ActionOn_HTextBox2_Validating
            AddHandler .RadioButton1.CheckedChanged, AddressOf ActionOn_RadioButton1_CheckedChanged
            AddHandler .RadioButton2.CheckedChanged, AddressOf ActionOn_RadioButton2_CheckedChanged
            AddHandler .CheckBox22.CheckedChanged, AddressOf ActionOn_CheckBox22_CheckedChanged
            AddHandler .yplan1_textbox.GotFocus, AddressOf ActionOn_Yplan1_textbox_GotFocus
            AddHandler .yplan2_textbox.GotFocus, AddressOf ActionOn_Yplan2_textbox_GotFocus
            AddHandler .yplan3_textbox.GotFocus, AddressOf ActionOn_Yplan3_textbox_GotFocus
            AddHandler .yplan4_textbox.GotFocus, AddressOf ActionOn_Yplan4_textbox_GotFocus
            AddHandler .yplan5_textbox.GotFocus, AddressOf ActionOn_Yplan5_textbox_GotFocus
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .agency_customcode_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .goalnm_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .objnm_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .progplannm_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .provnm_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .revnm_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .xname_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .servnm_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .trainnm_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox22.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .altcli_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox10.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox9.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox8.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox7.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .vision1_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .vision2_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .vision3_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .vision4_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .vision5_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .vision6_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .vision7_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .vision8_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .agency_name_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .agency_subname_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .agency_addr1_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .agency_addr2_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .agency_city_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .agency_state_combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .agency_zip_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .agency_phone_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .agency_bgpic_textbox.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Button1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown5.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown7.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown8.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown9.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown10.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown11.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown12.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown13.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown14.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown15.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown16.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox5.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox7.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox8.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox9.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox10.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox11.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox12.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox13.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox14.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox15.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox16.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox17.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox18.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox19.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox20.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox21.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox23.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .RadioButton1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Button2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .after_isp_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .date_form_Combo.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oAgencySettings
    End Sub

    Friend Sub ActionOn_CheckBox18_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAgencySettings
            If .CheckBox18.Checked Then
                .CheckBox19.CheckState = CheckState.Unchecked
                dsSysInfo.Tables("SysInfo").Rows(0)(137) = 0
            Else
                .CheckBox19.CheckState = CheckState.Checked
                dsSysInfo.Tables("SysInfo").Rows(0)(137) = 1
            End If
        End With 'oAgencySettings
    End Sub 'ActionOnCheckBox18_CheckedChanged

    Friend Sub ActionOn_CheckBox19_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAgencySettings

            If .CheckBox19.Checked Then
                .CheckBox18.CheckState = CheckState.Unchecked
                dsSysInfo.Tables("SysInfo").Rows(0)(137) = 1
            Else
                .CheckBox18.CheckState = CheckState.Checked
                dsSysInfo.Tables("SysInfo").Rows(0)(137) = 0
            End If

        End With 'oAgencySettings
    End Sub 'ActionOnCheckBox19_CheckedChanged

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oAgencySettings.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

    Friend Sub ActionOn_Agency_customcode_textbox_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAgencySettings

            If Not (InInit Or Canceling) Then
                If .agency_customcode_textbox.Text <> CurrCustomCode Then
                    Dim UserSaid As MsgBoxResult
                    UserSaid = MsgBox("Warning!  Changing this value may disable custom programming!  Are you certain you wish to continue?", MsgBoxStyle.Exclamation + MsgBoxStyle.YesNo)
                    If UserSaid = MsgBoxResult.No Then
                        .agency_customcode_textbox.Text = CurrCustomCode
                        dsSysInfo.Tables("SysInfo").Rows(0)(140) = CurrCustomCode
                    Else
                        CurrCustomCode = .agency_customcode_textbox.Text
                    End If
                End If
            End If

        End With 'oAgencySettings
    End Sub 'ActionOnAgency_customcode_textbox_TextChanged

    Friend Sub ActionOn_HTextBox1_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        'thisform.Pageframe1.page1.second_two_digit_yrs_textbox.value = this.value + 99
        oAgencySettings.HTextBox2.Text = oAgencySettings.HTextBox1.Text + 99

    End Sub

    Friend Sub ActionOn_HTextBox1_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        With oAgencySettings
            If .HTextBox1.Text < DatePart(DateInterval.Year, Now) - 90 And .HTextBox1.Text <= DatePart(DateInterval.Year, Now) Then
                MsgBox("Please enter a year within the last 90 years", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Invalid Year")
                .HTextBox1.Invalidate()
            End If

        End With 'oAgencySettings

        'retval=between(this.value,Year(date())-90,year(date()))
        'If .not.retval Then
        '    retval = 0
        '    timedmessage("Please enter a year within the last 90 years")
        'End If
        'Return retval

    End Sub 'ActionOnHTextBox1_Validating

    Friend Sub ActionOn_HTextBox2_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        'thisform.pageframe1.page1.first_two_digit_yrs_textbox.value=this.value-99
        oAgencySettings.HTextBox1.Text = oAgencySettings.HTextBox2.Text - 99

    End Sub 'ActionOnHTextBox2_LostFocus

    Friend Sub ActionOn_HTextBox2_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        With oAgencySettings
            If .HTextBox2.Text > DatePart(DateInterval.Year, Now) + 10 And .HTextBox2.Text <= DatePart(DateInterval.Year, Now) + 99 Then
                MsgBox("Please enter a year between 10 and 99 yeasr from now", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Invalid Year")
                .HTextBox2.Invalidate()
            End If

        End With 'oAgencySettings

        'retval=between(this.value,Year(date()+10),year(date())+99)
        'If .not.retval Then
        '    retval = 0
        '    timedmessage("Please enter a year between 10 and 99 yeasr from now")
        'End If
        'Return retval

    End Sub 'ActionOnHTextBox2_Validating

    Friend Sub ActionOn_RadioButton1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAgencySettings
            If .RadioButton1.Checked Then
                dsSysInfo.Tables("Sysinfo").Rows(0)(38) = "I"
                .RadioButton2.Checked = False
            Else
                dsSysInfo.Tables("Sysinfo").Rows(0)(38) = "First Name"
                .RadioButton2.Checked = True
            End If

        End With 'oAgencySettings
    End Sub 'ActionOnRadioButton1_CheckedChanged

    Friend Sub ActionOn_RadioButton2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAgencySettings
            If .RadioButton2.Checked Then
                dsSysInfo.Tables("Sysinfo").Rows(0)(38) = "First Name"
                .RadioButton1.Checked = False
            Else
                dsSysInfo.Tables("Sysinfo").Rows(0)(38) = "I"
                .RadioButton1.Checked = True
            End If

        End With 'oAgencySettings
    End Sub 'ActionOnRadioButton2_CheckedChanged

    Friend Sub ActionOn_CheckBox22_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAgencySettings
            If .CheckBox22.Checked Then '.no_client_checkbox.value Then
                If "" = .altcli_textbox.Text.Trim Then
                    ReferToCli = "People"
                Else
                    ReferToCli = mkplural(.altcli_textbox.Text.Trim)
                End If
            Else
                .altcli_textbox.Text = ""
                ReferToCli = "Client"
            End If

        End With 'oAgencySettings
    End Sub 'ActionOnCheckBox22_CheckedChanged
    Friend Sub ActionOn_Yplan1_textbox_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oAgencySettings
            TextToCheck = .yplan1_textbox.Text
            ControlBeingChecked = .yplan1_textbox
            .btnSpellChkr.Enabled = True

        End With 'oAgencySettings
    End Sub 'ActionOnYplan1_textbox_GotFocus

    Friend Sub ActionOn_Yplan2_textbox_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oAgencySettings
            TextToCheck = .yplan2_textbox.Text
            ControlBeingChecked = .yplan2_textbox
            .btnSpellChkr.Enabled = True

        End With 'oAgencySettings
    End Sub 'ActionOnYplan2_textbox_GotFocus

    Friend Sub ActionOn_Yplan3_textbox_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oAgencySettings
            TextToCheck = .yplan3_textbox.Text
            ControlBeingChecked = .yplan3_textbox
            .btnSpellChkr.Enabled = True

        End With 'oAgencySettings
    End Sub 'ActionOnYplan3_textbox_GotFocus

    Friend Sub ActionOn_Yplan4_textbox_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oAgencySettings
            TextToCheck = .yplan4_textbox.Text
            ControlBeingChecked = .yplan4_textbox
            .btnSpellChkr.Enabled = True

        End With 'oAgencySettings
    End Sub 'ActionOnYplan4_textbox_GotFocus

    Friend Sub ActionOn_Yplan5_textbox_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oAgencySettings
            TextToCheck = .yplan5_textbox.Text
            ControlBeingChecked = .yplan5_textbox
            .btnSpellChkr.Enabled = True

        End With 'oAgencySettings
    End Sub 'ActionOnYplan5_textbox_GotFocus

    Friend Sub ActionOn_Apply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            oAgencySettings.BindingContext(dsSysInfo.Tables("SysInfo")).EndCurrentEdit()
            daSysInfo.Update(dsSysInfo.Tables("SysInfo"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            SysInfoTrans.Commit()
            SysInfoTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save SysInfo changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dropconn(SysInfoConnection)
        dsSysInfo.Clear()
        GetAgencyData()

    End Sub

    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAgencySettings
            If .CheckBox22.Checked Then
                If "" = .altcli_textbox.Text.Trim Then
                    ReferToCli = "Person"
                Else
                    ReferToCli = .altcli_textbox.Text.Trim
                End If
            Else
                .altcli_textbox.Text = ""
                ReferToCli = "Client"
            End If
            ReferToCliS = IIf(ReferToCli = "People ", ReferToCli, mkplural(ReferToCli))
            visioname1 = IIf("" <> .vision1_textbox.Text, Trim(.vision1_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(118).trim)
            visioname2 = IIf("" <> .vision2_textbox.Text, Trim(.vision2_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(119).trim)
            visioname3 = IIf("" <> .vision3_textbox.Text, Trim(.vision3_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(120).trim)
            visioname4 = IIf("" <> .vision4_textbox.Text, Trim(.vision4_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(121).trim)
            visioname5 = IIf("" <> .vision5_textbox.Text, Trim(.vision5_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(122).trim)
            visioname6 = IIf("" <> .vision6_textbox.Text, Trim(.vision6_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(123).trim)
            visioname7 = IIf("" <> .vision7_textbox.Text, Trim(.vision7_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(124).trim)
            visioname8 = IIf("" <> .vision8_textbox.Text, Trim(.vision8_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(125).trim)
            ReferToGoal = IIf("" <> .goalnm_textbox.Text, Trim(.goalnm_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(30).trim)
            ReferToPlan = IIf("" <> .progplannm_textbox.Text, Trim(.progplannm_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(75).trim)
            ReferToTrain = IIf("" <> .trainnm_textbox.Text, Trim(.trainnm_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(115).trim)
            ReferToServ = IIf("" <> .servnm_textbox.Text, Trim(.servnm_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(98).trim)
            ReferToObj = IIf("" <> .objnm_textbox.Text, Trim(.objnm_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(68).trim)
            If "" = .provnm_textbox.Text.Trim Then
                ReferToProv = "Service Provider"
            Else
                ReferToProv = .provnm_textbox.Text.Trim
            End If
            ReferToQMRP = IIf("" <> .revnm_textbox.Text, Trim(.revnm_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(90).trim) 'trim(thisform.dataray[1,12]))
            xCaseMan = IIf("" <> .xname_textbox.Text, Trim(.xname_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(128).trim) 'trim(thisform.dataray[1,13]))
            KeepOpen = IIf(.CheckBox8.CheckState = CheckState.Unchecked, False, True)
            thisagency = IIf("" <> .agency_name_textbox.Text, Trim(.agency_name_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(3).trim) 'trim(thisform.dataray[1,26]))
            thissubagency = IIf("" <> .agency_subname_textbox.Text, Trim(.agency_subname_textbox.Text), dsSysInfo.Tables("SysInfo").Rows(0)(139).trim) 'trim(thisform.dataray[1,44]))
        End With 'oAgencySettings
        'If thisform.pageframe1.page1.spinner1.value = 0 Then
        '    If Type("_screen.Autologoff") = "O" Then
        '        '_screen.autologoff.enabled=.f.
        '    End If
        'Else
        '    timeoutintervalinseconds = (thisform.pageframe1.page1.spinner1.value * 60) - 6
        '    messageboxtimeout = 0
        '    If timeoutintervalinseconds > 0 Then
        '        If Type("_screen.Autologoff") = "U" Then
        '            _screen.addobject("Autologoff", "Autologoff")
        '        End If
        '        'messageboxtimeout=(thisform.dataray[1,43]*60000)
        '    End If
        '    '_screen.autologoff.enabled=.t.
        'End If
        Try
            oAgencySettings.BindingContext(dsSysInfo.Tables("SysInfo")).EndCurrentEdit()
            daSysInfo.Update(dsSysInfo.Tables("SysInfo"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            SysInfoTrans.Commit()
            SysInfoTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save SysInfo changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        SetEpoch()
        dsSysInfo.Clear()
        dsSysInfo.Dispose()
        dsSysInfo = Nothing
        daSysInfo.Dispose()
        daSysInfo = Nothing

    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Canceling = True
        SysInfoTrans.Rollback()
        dsSysInfo.Clear()
        dsSysInfo.Dispose()
        dsSysInfo = Nothing
        daSysInfo.Dispose()
        daSysInfo = Nothing

    End Sub 'ActionOnCancelClick
End Class
