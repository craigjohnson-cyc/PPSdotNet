Imports System.Data.Odbc
Imports System.IO

Public Class cusBehaviorCliScres
    'Friend WithEvents CliScresForm As PPSmain.CliScres
    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oCliScres As cntCliScres

    Friend AllStaffTable As New DataTable

    'Data Adapters
    Friend daSupports As New OdbcDataAdapter
    Friend daTimeSlip As New OdbcDataAdapter
    Friend daBillInfo As New OdbcDataAdapter
    Friend da_Contacts As New OdbcDataAdapter
    Friend da_TeamMbr As New OdbcDataAdapter
    Friend da_Meds As New OdbcDataAdapter
    Friend da_Assisdev As New OdbcDataAdapter
    Friend da_Schedule As New OdbcDataAdapter
    Friend daCli As New OdbcDataAdapter
    Friend daDSM4Diag As New OdbcDataAdapter

    'Data Sets
    Friend dsSupports As New DataSet
    Friend dsTimeSlip As New DataSet
    Friend dsBillInfo As New DataSet
    Friend Shared ds_Contacts As New DataSet
    Friend Shared ds_TeamMbr As New DataSet
    Friend ds_Meds As New DataSet
    Friend ds_Assisdev As New DataSet
    Friend ds_Schedule As New DataSet
    Friend dsCli As New DataSet
    Friend Shared dsDSM4Diag As New DataSet

    'Connections
    Private SupportsConnection As New OdbcConnection(strconn)
    Private TimeSlipConnection As New OdbcConnection(strconn)
    Private BillInfoConnection As New OdbcConnection(strconn)
    Private Contacts_Connection As New OdbcConnection(strconn)
    Private TeamMbr_Connection As New OdbcConnection(strconn)
    Private Meds_Connection As New OdbcConnection(strconn)
    Private Assisdev_Connection As New OdbcConnection(strconn)
    Private Schedule_Connection As New OdbcConnection(strconn)
    Friend oConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private SupportsCmd As OdbcCommand
    Private TimeSlipCmd As OdbcCommand
    Private BillInfoCmd As OdbcCommand
    Private Contacts_Cmd As OdbcCommand
    Private TeamMbr_Cmd As OdbcCommand
    Private Meds_Cmd As OdbcCommand
    Private Assisdev_Cmd As OdbcCommand
    Private Schedule_Cmd As OdbcCommand
    Friend SqlDeleteCommand1 As New OdbcCommand
    Friend SqlInsertCommand1 As New OdbcCommand
    Friend SqlSelectCommand1 As New OdbcCommand
    Friend SqlUpdateCommand1 As New OdbcCommand

    'ODBC Transactions
    Private SupportsTrans As OdbcTransaction
    Private TimeSlipTrans As OdbcTransaction
    Private BillInfoTrans As OdbcTransaction
    Private Contacts_Trans As OdbcTransaction
    Private TeamMbr_Trans As OdbcTransaction
    Private Meds_Trans As OdbcTransaction
    Private Assisdev_Trans As OdbcTransaction
    Private Schedule_Trans As OdbcTransaction

    'Transaction Flags
    Friend SupportsTransCommitted As Boolean
    Friend Contacts_TransCommitted As Boolean
    Friend TeamMbr_TransCommitted As Boolean
    Friend Meds_TransCommitted As Boolean
    Friend Assisdev_TransCommitted As Boolean
    Friend Schedule_TransCommitted As Boolean


    'Friend origHeight As Integer
    'Friend origWidth As Integer
    'Friend MouseIsDown As Integer = 0

    Friend Structure struObjNo
        Friend ObjNo As String
        Friend ObjKey As Integer
    End Structure

    Friend Structure struAllClient
        Friend ClientNo As String
        Friend Client_key As String
        Friend nClient_key As Integer
    End Structure

    Friend ObjNoRay() As struObjNo
    Friend Shared clino_TextOrigValue As String
    Friend Shared closeconnect As Boolean
    Friend Shared AllCliRay(0) As struAllClient
    'Friend Shared ContactRay(0, 17)
    Friend Shared key2use As Integer
    Friend Shared timearray(20) As Date
    Friend Shared reactivating As Boolean = False


    Private nCurrentCli As Integer = -9

    Private Declare Auto Function SendMessage Lib "user32" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

    Private Declare Auto Function SendMessageA Lib "user32" (ByVal hwnd As IntPtr, ByVal wMsg As IntPtr, ByVal wParam As IntPtr, ByVal lParam As IntPtr) As IntPtr
    'Code (argl_hChildWnd is the handle of the Edit window into the combo) SendMessageA(argl_hChildWnd, New IntPtr(WM_SETTEXT), IntPtr.Zero, "www.thatsite.com" )

    Friend Sub ActionOnCliScres_Load(ByRef oCtrl As cntCliScres, ByRef oForm As PPSDotNet.Form1)

        Dim WM_SETREDRAW As Integer
        WM_SETREDRAW = 11 '0xB
        SendMessageA(PPSMainForm.Handle, New IntPtr(WM_SETREDRAW), IntPtr.Zero, IntPtr.Zero)
        'SendMessageA(oCliScres.Handle, New IntPtr(WM_SETREDRAW), IntPtr.Zero, IntPtr.Zero)
        'If reactivating = False Then
        Dim z As Integer

        ContainerOpen = True
        oCliScres = oCtrl
        oMainForm = oForm

        ' Bind the various container controls 
        ' to procedures of this class
        '------------------------------------
        PerformLogicBindings()

        ''Create a new form object and set 
        ''a reference to this behavior class
        ''----------------------------------
        'CliScresForm = New PPSmain.CliScres
        'CliScresForm.SetBehaviorReference(Me)

        With oCliScres
            For z = 0 To .TabControl1.Controls.Count
                If .TabControl1.Controls.Item(z).Name = CliScresPage Then
                    .TabControl1.SelectedIndex = z
                    Exit For
                End If
            Next
        End With

        'Set SQL Transaction Flags
        '-------------------------
        SupportsTransCommitted = True
        Contacts_TransCommitted = True
        SupportsTransCommitted = True
        TeamMbr_TransCommitted = True
        Meds_TransCommitted = True
        Assisdev_TransCommitted = True
        Schedule_TransCommitted = True

        If openclikey <> nCurrentCli Then
            If nCurrentCli = -9 Then
                'Load Data
                '---------
                LoadPicklists()
                SetInitialValues()
                LoadContainerData()

                'Initial load, format container
                '------------------------------
                FormatContainer()
            Else
                'Empty all datasets
                '------------------
                dsDSM4Diag.Clear()
                dsCli.Clear()
                dsSupports.Clear()
                ds_Contacts.Clear()
                ds_TeamMbr.Clear()
                ds_Meds.Clear()
                ds_Assisdev.Clear()

                'Load Data
                '---------
                LoadContainerData()
            End If
            nCurrentCli = openclikey

        Else
            'Restablish the SQL Transactions
            '-------------------------------
            StartSupportsTransaction()
            StartContactsTransaction()
            StartTeamMbrTransaction()
            StartMedsTransaction()
            StartAssisdevTransaction()
            StartScheduleTransaction()
            'just redisplay the CliScres container
            '-------------------------------------
        End If


        '.ShowDialog()
        oCliScres.Visible = True
        oCliScres.btnSpellChkr.Enabled = False

    End Sub 'ActionOnCliScres_Load

    Private Sub PerformLogicBindings()
        'TODO:  In the Action on G2Ok click, in the error condition, reinstate 
        '       the call the g2Cancel_Click
        With oCliScres
            ' Bind GSel1 to the behavior class
            '---------------------------------
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionOnDataGrid1_CurrentCellChanged
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_g1Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_g1Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_g1Delete_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_g1OK_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_g1Cancel_Click
            AddHandler .GSel1.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCustom.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCancel.GotFocus, AddressOf ActionDisableSpellChkr


            ' Bind GSel2 to the Behavior class
            '---------------------------------
            AddHandler .GSel2.DataGrid.CurrentCellChanged, AddressOf ActionOnDataGrid2_CurrentCellChanged
            AddHandler .GSel2.gInsert.Click, AddressOf ActionOn_g2Insert_Click
            AddHandler .GSel2.gOK.Click, AddressOf ActionOn_g2OK_Click
            AddHandler .GSel2.gCancel.Click, AddressOf ActionOn_g2Cancel_Click
            AddHandler .GSel2.gEdit.Click, AddressOf ActionOn_g2Edit_Click
            AddHandler .GSel2.gDelete.Click, AddressOf ActionOn_g2Delete_Click
            AddHandler .GSel2.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gCustom.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            ' Bind GSel3 to the Behavior class
            '---------------------------------
            AddHandler .GSel3.DataGrid.CurrentCellChanged, AddressOf ActionOnDataGrid3_CurrentCellChanged
            AddHandler .GSel3.gInsert.Click, AddressOf ActionOn_g3Insert_Click
            AddHandler .GSel3.gOK.Click, AddressOf ActionOn_g3OK_Click
            AddHandler .GSel3.gCancel.Click, AddressOf ActionOn_g3Cancel_Click
            AddHandler .GSel3.gEdit.Click, AddressOf ActionOn_g3Edit_Click
            AddHandler .GSel3.gDelete.Click, AddressOf ActionOn_g3Delete_Click
            AddHandler .GSel3.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gCustom.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            ' Bind GSel4 to the Behavior class
            '---------------------------------
            AddHandler .GSel4.DataGrid.CurrentCellChanged, AddressOf ActionOnDataGrid4_CurrentCellChanged
            AddHandler .GSel4.gInsert.Click, AddressOf ActionOn_g4_Insert_Click
            AddHandler .GSel4.gOK.Click, AddressOf ActionOn_g4_OK_Click
            AddHandler .GSel4.gCancel.Click, AddressOf ActionOn_g4_Cancel_Click
            AddHandler .GSel4.gEdit.Click, AddressOf ActionOn_g4_Edit_Click
            AddHandler .GSel4.gDelete.Click, AddressOf ActionOn_g4_Delete_Click
            AddHandler .GSel4.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gCustom.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            ' Bind Gsel5 to the Behavior class
            '---------------------------------
            AddHandler .GSel5.DataGrid.CurrentCellChanged, AddressOf ActionOnDataGrid5_CurrentCellChanged
            AddHandler .GSel5.gInsert.Click, AddressOf ActionOn_g5_Insert_Click
            AddHandler .GSel5.gOK.Click, AddressOf ActionOn_g5_OK_Click
            AddHandler .GSel5.gCancel.Click, AddressOf ActionOn_g5_Cancel_Click
            AddHandler .GSel5.gEdit.Click, AddressOf ActionOn_g5_Edit_Click
            AddHandler .GSel5.gDelete.Click, AddressOf ActionOn_g5_Delete_Click
            AddHandler .GSel5.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel5.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel5.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel5.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel5.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel5.gCustom.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel5.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel5.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            ' Bind Gsel6 to the Behavior class
            '---------------------------------
            AddHandler .GSel6.DataGrid.CurrentCellChanged, AddressOf ActionOnDataGrid6_CurrentCellChanged
            AddHandler .GSel6.gInsert.Click, AddressOf ActionOn_g6_Insert_Click
            AddHandler .GSel6.gOK.Click, AddressOf ActionOn_g6_OK_Click
            AddHandler .GSel6.gCancel.Click, AddressOf ActionOn_g6_Cancel_Click
            AddHandler .GSel6.gEdit.Click, AddressOf ActionOn_g6_Edit_Click
            AddHandler .GSel6.gDelete.Click, AddressOf ActionOn_g6_Delete_Click
            AddHandler .GSel6.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel6.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel6.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel6.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel6.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel6.gCustom.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel6.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel6.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            ' Bind Gsel7 to the Behavior class
            '---------------------------------
            AddHandler .GSel7.DataGrid.CurrentCellChanged, AddressOf ActionOnDataGrid7_CurrentCellChanged
            AddHandler .GSel7.gInsert.Click, AddressOf ActionOn_g7_Insert_Click
            AddHandler .GSel7.gOK.Click, AddressOf ActionOn_g7_OK_Click
            AddHandler .GSel7.gCancel.Click, AddressOf ActionOn_g7_Cancel_Click
            AddHandler .GSel7.gEdit.Click, AddressOf ActionOn_g7_Edit_Click
            AddHandler .GSel7.gDelete.Click, AddressOf ActionOn_g7_Delete_Click
            AddHandler .GSel7.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel7.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel7.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel7.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel7.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel7.gCustom.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel7.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel7.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            ' Bind cntCliScres controls to the Behavior class
            '------------------------------------------------
            AddHandler .Contacts.Click, AddressOf ActionOnContacts_Click
            AddHandler .cliname_Text1.LostFocus, AddressOf ActionOn_cliname_Text1_LostFocus
            AddHandler .cliname_Text2.GotFocus, AddressOf ActionOn_cliname_Text2_GotFocus
            AddHandler .cliname_Text2.LostFocus, AddressOf ActionOn_cliname_Text2_LostFocus
            AddHandler .cliname_Text3.GotFocus, AddressOf ActionOn_cliname_Text3_GotFocus
            AddHandler .cliname_Text3.LostFocus, AddressOf ActionOn_cliname_Text3_LostFocus
            AddHandler .sex_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .sex_Combo.SelectedValueChanged, AddressOf ActionOn_sex_Combo_SelectedValueChanged
            AddHandler .clino_Text.LostFocus, AddressOf ActionOn_clino_Text_LostFocus
            AddHandler .clino_Text.GotFocus, AddressOf ActionOn_clino_Text_GotFocus
            AddHandler .clino_Text.Validating, AddressOf ActionOn_clino_Text_Validating
            AddHandler .Button1.Click, AddressOf ActionOnButton1_Click
            AddHandler .Button2.Click, AddressOf ActionOnButton2_Click
            AddHandler .Button3.Click, AddressOf ActionOnButton3_Click
            AddHandler .Button4.Click, AddressOf ActionOnButton4_Click
            AddHandler .Check1.CheckStateChanged, AddressOf ActionOnCheck1_CheckStateChanged
            AddHandler .btnApply.Click, AddressOf ActionOnApplyClick
            AddHandler .btnCancel.Click, AddressOf ActionOnCancelClick
            AddHandler .btnOK.Click, AddressOf ActionOnOkClick
            AddHandler .Contacts.Enter, AddressOf ActionOnContacts_Enter
            AddHandler .TabControl1.SelectedIndexChanged, AddressOf ActionOnTabControl1_SelectedIndexChanged
            AddHandler .Command1.Click, AddressOf ActionOnCommand1_Click
            AddHandler .ComboBox1.SelectedIndexChanged, AddressOf ActionOnComboBox1_SelectedIndexChanged
            AddHandler .ComboBox2.SelectedIndexChanged, AddressOf ActionOnComboBox2_SelectedIndexChanged
            AddHandler .ComboBox3.SelectedIndexChanged, AddressOf ActionOnComboBox3_SelectedIndexChanged
            AddHandler .ComboBox4.SelectedIndexChanged, AddressOf ActionOnComboBox4_SelectedIndexChanged
            AddHandler .cliname_Text1.GotFocus, AddressOf ActionOn_cliname_Text1_GotFocus
            AddHandler .provider_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .provider_Combo.Validating, AddressOf ActionOnProvider_Combo_Validating
            AddHandler .ru_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .ru_Combo.Validating, AddressOf ActionOn_ru_Combo_Validating
            AddHandler .progloc_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .progloc_Combo.Validating, AddressOf ActionOnProgloc_Combo_Validating
            AddHandler .status_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .status_Combo.Validating, AddressOf ActionOnStatus_Combo_Validating
            AddHandler .progtype_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .progtype_Combo.Validating, AddressOf ActionOnProgtype_Combo_Validating
            AddHandler .ssn_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .address1_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .address2_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .city_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .state_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .objno_Combo.SelectedIndexChanged, AddressOf ActionOn_objno_Combo_SelectedIndexChanged
            AddHandler .zip_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .maid_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .hphone_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .wphone_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .marital_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text15.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .cli_dob_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Check1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .PictureFileName.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Button1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Button2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .race_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text23.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text24.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text25.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text26.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .admiss_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .countyleg_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .countybirth_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .caseman_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .excaseman_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .locat_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .dayprog_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .medicare_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .medicaid_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text5.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .lastpdp_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .nextpdp_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .assisdev_Edit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .langus_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .commlvle_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .commmode_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .commlvlr_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .commodr_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .mentfunc_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .adapfunc_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .mobility_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .mobassist_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .armhand_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .vocaskills_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .adaptdev_Edit.GotFocus, AddressOf ActionOnAdaptdev_Edit_GotFocus
            AddHandler .langspok_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .educalvl_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .social_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .transfer_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .toilet_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .eating_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .meal_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .bathing_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .dressing_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .grooming_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .title_Text.GotFocus, AddressOf ActionOnTitle_Text_GotFocus
            AddHandler .subtitle_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .supp_start.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .supp_endd.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .reascomp_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .code1_contact_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .code2_phone_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .code3_othrinfo_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .supp_resp_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .supp_notes_Edit.GotFocus, AddressOf ActionOnSupp_notes_Edit_GotFocus
            AddHandler .mr_Check.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .dd_Check.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pd_Check.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .hr24_check.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .dental_edit.GotFocus, AddressOf ActionOnDental_edit_GotFocus
            AddHandler .gen_diag_Edit.GotFocus, AddressOf ActionOnGen_diag_Edit_GotFocus
            AddHandler .allerg_Edit.GotFocus, AddressOf ActionOnAllerg_Edit_GotFocus
            AddHandler .height_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .complexion_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .vision_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .seizure_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .weight_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .eye_color_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .hearing_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .health_phys_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Command1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .hair_color_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .health_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .blood_type_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .med_alert_Edit.GotFocus, AddressOf ActionOnMed_alert_Edit_GotFocus
            AddHandler .med_adapt_Edit.GotFocus, AddressOf ActionOnMed_adapt_Edit_GotFocus
            AddHandler .diet_Edit.GotFocus, AddressOf ActionOnDiet_Edit_GotFocus
            AddHandler .id_marks_Edit.GotFocus, AddressOf ActionOnId_marks_Edit_GotFocus
            AddHandler .hurt_self_freq_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .hurt_othr_freq_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .dest_prop_freq_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .disr_beh_freq_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .rept_freq_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .off_freq_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .wib_freq_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .uncoop_freq_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .wander_freq_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pica_freq_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .hurt_self__sev_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .hurt_othr_sev_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .dest_prop_sev_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .disr_beh_sev_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .rept_sev_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .off_sev_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .wib_sev_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .uncoop_sev_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .wander_sev_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pica_sev_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .behavadapt_Text.GotFocus, AddressOf ActionOnBehavadapt_Text_GotFocus
            AddHandler .intakstat_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .rep_payee_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .DetDate.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .detcode_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .SvcDate.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .AppDate.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .provision_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .classasuit_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .lastplace_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .volunteer_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .visitor_rs_Edit.GotFocus, AddressOf ActionOnVisitor_rs_Edit_GotFocus
            AddHandler .religion_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .relig_note_Edit.GotFocus, AddressOf ActionOnRelig_note_Edit_GotFocus
            AddHandler .dayplace_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .resprior_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .resplace_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .namerele_Check.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .legalcomp_Check.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .photoclr_Check.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .dol_adjuca.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .treason_Edit.GotFocus, AddressOf ActionOnTreason_Edit_GotFocus
            AddHandler .TermDate.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .discsum_Edit.GotFocus, AddressOf ActionOnDiscsum_Edit_GotFocus
            AddHandler .ComboBox1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .ComboBox2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .ComboBox3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .ComboBox4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox1.TextChanged, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox2.TextChanged, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox3.TextChanged, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox4.TextChanged, AddressOf ActionDisableSpellChkr
            AddHandler .Spinner1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Spinner2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Button3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Button4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .guardiantypecode_text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .DateTimePicker2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .relation_Pickfly.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .contact_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .fam_contacts_address_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .fam_contacts_address2_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .fam_contacts_city_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .fam_contacts_state_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .fam_contacts_zip_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .guardian_Check.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .emergency_Check.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .nextofkin_Check.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .grdntype_combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .DateTimePicker1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .selseq_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .fam_contacts_ssn_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .fam_contacts_dob_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .fam_contacts_hphone_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .fam_contacts_wphone_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .fam_contacts_pager_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .fam_contacts_cellphone_text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .fam_contacts_email_text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .contact_method_combo.GotFocus, AddressOf ActionDisableSpellChkr

            ' Bind cntCliScres Team Member controls to the Behavior class
            '------------------------------------------------------------
            AddHandler .tmbr_role_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .tmbr_address_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .tmbr_address2_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .tmbr_city_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .tmbr_state_combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .tmbr_zip_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .tmbr_phone_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .isp_Check1.GotFocus, AddressOf ActionDisableSpellChkr

            ' Bind cntCliScres Medicine controls to the Behavior class
            '---------------------------------------------------------
            AddHandler .medicine_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .med_start.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .med_endd.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .dosage_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .route_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .med_freq_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .md_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .psych_Check.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .antidepres_check.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .mdphone_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .mdfax_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .precount_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .lastcount_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .count_date.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .generic_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .timeday_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .reason4_Edit.TextChanged, AddressOf ActionOnReason4_Edit_TextChanged
            AddHandler .seffects_Edit.GotFocus, AddressOf ActionOnSeffects_Edit_GotFocus
            AddHandler .med_notes_Edit.GotFocus, AddressOf ActionOnMed_notes_Edit_GotFocus

            ' Bind cntCliScres Schedule controls to the Behavior class
            '---------------------------------------------------------
            AddHandler .objno_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .progtitle_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .resp_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .location_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .time_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .sched_Spinner1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .sched_Spinner2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .mon_CheckBox1.CheckedChanged, AddressOf ActionDisableSpellChkr
            AddHandler .mon_CheckBox1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .tues_CheckBox2.CheckedChanged, AddressOf ActionDisableSpellChkr
            AddHandler .tues_CheckBox2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .wed_CheckBox3.CheckedChanged, AddressOf ActionDisableSpellChkr
            AddHandler .wed_CheckBox3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .thur_checkbox4.CheckedChanged, AddressOf ActionDisableSpellChkr
            AddHandler .thur_checkbox4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .fri_CheckBox5.CheckedChanged, AddressOf ActionDisableSpellChkr
            AddHandler .fri_CheckBox5.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .sat_CheckBox6.CheckedChanged, AddressOf ActionDisableSpellChkr
            AddHandler .sat_CheckBox6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .sun_CheckBox7.CheckedChanged, AddressOf ActionDisableSpellChkr
            AddHandler .sun_CheckBox7.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .rmon_CheckBox8.CheckedChanged, AddressOf ActionDisableSpellChkr
            AddHandler .rmon_CheckBox8.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .rtues_CheckBox9.CheckedChanged, AddressOf ActionDisableSpellChkr
            AddHandler .rtues_CheckBox9.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .rwed_CheckBox10.CheckedChanged, AddressOf ActionDisableSpellChkr
            AddHandler .rwed_CheckBox10.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .rthur_CheckBox11.CheckedChanged, AddressOf ActionDisableSpellChkr
            AddHandler .rthur_CheckBox11.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .rfri_CheckBox12.CheckedChanged, AddressOf ActionDisableSpellChkr
            AddHandler .rfri_CheckBox12.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .rsat_CheckBox13.CheckedChanged, AddressOf ActionDisableSpellChkr
            AddHandler .rsat_CheckBox13.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .rsun_CheckBox14.CheckedChanged, AddressOf ActionDisableSpellChkr
            AddHandler .rsun_CheckBox14.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .do_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .do_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .record_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .record_Combo.GotFocus, AddressOf ActionDisableSpellChkr

            ' Bind cntCliScres Assisstive Devices controls to the Behavior class
            '-------------------------------------------------------------------
            AddHandler .devicetype_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .domain_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .namenumber_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .replacelife_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .maintype_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .maintsched_Text.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .how2get1_Edit.GotFocus, AddressOf ActionOnHow2get1_Edit_GotFocus
            AddHandler .Combo3.GotFocus, AddressOf ActionDisableSpellChkr
        End With 'oCliScres

    End Sub

    Private Sub LoadContainerData()
        Dim z As Integer = 0
        key2use = openclikey
        getconn()
        Dim tq As String
        If permitted("PLANS", "SELECT") Then
            tq = "select clientno,ssn,admitted,fname,mname,lname,aka,address,address2,city,state,zip,sex,maidnm,hphone,wphone,marital,birthday,bill_id,bill_code,group1,group2,wphonext,countleg,county,resp_key,excaseman,location,dayprogram,medicare,medicaid,"
            tq = tq & "(select top 1 effective from plans where plans.effective<=getdate() and plans.client_key=clients.client_key order by effective desc) as lastpdp,(select top 1 effective from plans where plans.effective>getdate() and plans."
            tq = tq & "client_key=clients.client_key order by effective) as nextpdp,ethnic,homewaiver,recstsupp,reppayee,employer,emptype,hiredate,hrlyrate,costtrans,empnohrs,paymonth,payamt,costtools,uimasocsec,uimassi,uimava,uimatrust,uimarb,uimapen,"
            tq = tq & "uimaint,uimaothr,incnote,svbank1,svaccct1,svcosign1,svstmt1,svbal1,svbank2,svaccct2,svcosign2,svstmt2,svbal2,svbank3,svaccct3,svcosign3,svstmt3,svbal3,chkbank1,chkacct1,chkcosign1,chkstmt1,chkbal1,chkbank2,chkacct2,chkcosign2,"
            tq = tq & "chkstmt2,chkbal2,chkbank3,chkacct3,chkcosign3,chkstmt3,chkbal3,olades1,olaval1,olades2,olaval2,olades3,olaval3,olades4,olaval4,olades5,olaval5,propval,vehicval,plotval,insval,totalasset,assetmon,assetyear,mr,dd,pd,care_24hr,"
            tq = tq & "dsmdiag,diag,allergies,bloodtype,height,weight,complexton,eyecolor,haircolor,vision,hearing,health,seizure,physician,medalert,medadapt,diet,idmarks,assisdev,langus,commlvle,commmode,commlvlr,commmodr,mentfunc,adapfunc,mobility,"
            tq = tq & "mobassist,armhand,vocaskills,adaptdev,langspok,educalvl,social,transfer,toilet,eating,meal,bathing,dressing,grooming,selffreq,othrfreq,destrfreq,disrfreq,reptfreq,offfreq,wibfreq,uncoopfreq,wanderfreq,picafreq,selfsev,othrsev,"
            tq = tq & "destrsev,disrsev,reptsev,offsev,wibsev,uncoopsev,wandersev,picasev,behavadapt,intakestat,detdate,detcode,svcdate,appdate,provision,classasuit,lastplace,volunteer,visitor_rs,religion,relig_note,dayplace,resprior,resplace,namerele,"
            tq = tq & "photoclr,legalcomp,dol_adjuca,treason,termdate,discsum,pictureext,picfilename,is_uscitz,a_num,a_numexpdt,client_key from clients where client_key=" & key2use.ToString.Trim
        Else
            tq = "select clientno,ssn,admitted,fname,mname,lname,aka,address,address2,city,state,zip,sex,maidnm,hphone,wphone,marital,birthday,bill_id,bill_code,group1,group2,wphonext,countleg,county,resp_key,excaseman,location,dayprogram,medicare,medicaid,"
            tq = tq & "null as lastpdp,null as nextpdp,ethnic,homewaiver,recstsupp,reppayee,employer,emptype,hiredate,hrlyrate,costtrans,empnohrs,paymonth,payamt,costtools,uimasocsec,uimassi,uimava,uimatrust,uimarb,uimapen,uimaint,uimaothr,incnote,"
            tq = tq & "svbank1,svaccct1,svcosign1,svstmt1,svbal1,svbank2,svaccct2,svcosign2,svstmt2,svbal2,svbank3,svaccct3,svcosign3,svstmt3,svbal3,chkbank1,chkacct1,chkcosign1,chkstmt1,chkbal1,chkbank2,chkacct2,chkcosign2,chkstmt2,chkbal2,chkbank3,"
            tq = tq & "chkacct3,chkcosign3,chkstmt3,chkbal3,olades1,olaval1,olades2,olaval2,olades3,olaval3,olades4,olaval4,olades5,olaval5,propval,vehicval,plotval,insval,totalasset,assetmon,assetyear,mr,dd,pd,care_24hr,dsmdiag,diag,allergies,"
            tq = tq & "bloodtype,height,weight,complexton,eyecolor,haircolor,vision,hearing,health,seizure,physician,medalert,medadapt,diet,idmarks,assisdev,langus,commlvle,commmode,commlvlr,commmodr,mentfunc,adapfunc,mobility,mobassist,armhand,"
            tq = tq & "vocaskills,adaptdev,langspok,educalvl,social,transfer,toilet,eating,meal,bathing,dressing,grooming,selffreq,othrfreq,destrfreq,disrfreq,reptfreq,offfreq,wibfreq,uncoopfreq,wanderfreq,picafreq,selfsev,othrsev,destrsev,disrsev,"
            tq = tq & "reptsev,offsev,wibsev,uncoopsev,wandersev,picasev,behavadapt,intakestat,detdate,detcode,svcdate,appdate,provision,classasuit,lastplace,volunteer,visitor_rs,religion,relig_note,dayplace,resprior,resplace,namerele,photoclr,"
            tq = tq & "legalcomp,dol_adjuca,treason,termdate,discsum,pictureext,picfilename,is_uscitz,a_num,a_numexpdt,client_key from clients where client_key=" & key2use.ToString.Trim
        End If

        daCli.DeleteCommand = New OdbcCommand
        daCli.InsertCommand = New OdbcCommand
        daCli.SelectCommand = New OdbcCommand
        daCli.UpdateCommand = New OdbcCommand

        'dsCli.Tables.Add("Table")
        'dsCli.Tables(0).Columns.Add("clientno")

        'Dim tmcli As New System.Data.Common.DataTableMapping("Clients", "Clients")

        'daCli.TableMappings.Add(tmcli)
        'dsCli.Tables(0).Columns.Add(
        Try
            oCmd.CommandText = tq
            daCli.SelectCommand = oCmd
            daCli.Fill(dsCli, "Table")
        Catch ex As Exception
            MsgBox("Error: Unable to access client's goals - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Client Goals")
        End Try

        Dim fieldray(dsCli.Tables(0).Columns.Count) As String
        Dim Nopost(dsCli.Tables(0).Columns.Count) As Boolean
        Dim postedfields As Integer = dsCli.Tables(0).Columns.Count
        Dim mapray(dsCli.Tables(0).Columns.Count) As System.Data.Common.DataColumnMapping
        Dim yyy As Integer = 0
        For z = 0 To dsCli.Tables(0).Columns.Count - 1
            fieldray(z) = dsCli.Tables(0).Columns(z).ColumnName
            Nopost(z) = False
            If Not Nopost(z) Then
                mapray(yyy) = New System.Data.Common.DataColumnMapping(fieldray(z), fieldray(z))
                yyy = yyy + 1
            End If
        Next

        'daCli.TableMappings.AddRange(New System.Data.Common.DataTableMapping() {New System.Data.Common.DataTableMapping("Table", "clients", mapray)})

        daCli.DeleteCommand.CommandText = "DELETE FROM clients WHERE (client_key = @Original_client_key)"
        daCli.DeleteCommand.Connection = oConnection
        daCli.DeleteCommand.Parameters.Add(New System.Data.Odbc.OdbcParameter("@Original_client_key", System.Data.Odbc.OdbcType.Int, 4, System.Data.ParameterDirection.Input, False, CType(0, Byte), CType(0, Byte), "client_key", System.Data.DataRowVersion.Original, Nothing))

        Dim Instext As String
        Dim Valstr As String
        Dim Uptext As String
        Uptext = "update clients set "
        Instext = "INSERT INTO clients ("
        Valstr = ") VALUES ("
        For z = 0 To dsCli.Tables(0).Columns.Count - 1
            If Not Nopost(z) Then
                Instext = Instext & fieldray(z) & ", "
                Valstr = "@" & Valstr & fieldray(z) & ", "
                Uptext = Uptext & fieldray(z) & "= @" & fieldray(z) & ", "
                Dim cmcli As New System.Data.Common.DataColumnMapping(fieldray(z), fieldray(z))
                'daCli.TableMappings(0).ColumnMappings.Add(cmcli)
            End If
        Next
        Instext = Instext.Substring(0, Instext.Length - 2)
        Valstr = Valstr.Substring(0, Valstr.Length - 2)
        Instext = Instext & Valstr & ")"
        Uptext = Uptext.Substring(0, Uptext.Length - 2)
        Uptext = Uptext & " WHERE CLIENT_KEY=" & openclikey.ToString.Trim

        daCli.InsertCommand.CommandText = Instext & "; " & daCli.SelectCommand.CommandText
        daCli.InsertCommand.Connection = oConnection
        daCli.UpdateCommand.CommandText = Uptext
        daCli.UpdateCommand.Connection = oConnection
        For z = 0 To dsCli.Tables(0).Columns.Count - 1
            If Not Nopost(z) Then
                Dim mytype As System.Data.Odbc.OdbcType
                mytype = ConvertType(dsCli.Tables(0).Columns(z).DataType.Name)
                daCli.InsertCommand.Parameters.Add(New System.Data.Odbc.OdbcParameter("@" & fieldray(z), mytype))
                daCli.InsertCommand.Parameters(z).SourceColumn = fieldray(z)
                daCli.UpdateCommand.Parameters.Add(New System.Data.Odbc.OdbcParameter("@" & fieldray(z), mytype))
                daCli.UpdateCommand.Parameters(z).SourceColumn = fieldray(z)
            End If
        Next
        '1	clientno	40	hiredate	79	chkstmt2	118	health		157	picafreq
        '2	ssn			41	hrlyrate	80	chkbal2		119	seizure		158	selfsev
        '3	admitted	42	costtrans	81	chkbank3	120	physician	159	othrsev
        '4	fname		43	empnohrs	82	chkacct3	121	medalert	160	destrsev
        '5	mname		44	paymonth	83	chkcosign3	122	medadapt	161	disrsev
        '6	lname		45	payamt		84	chkstmt3	123	diet		162	reptsev
        '7	aka			46	costtools	85	chkbal3		124	idmarks		163	offsev
        '8	address		47	uimasocsec	86	olades1		125	assisdev	164	wibsev
        '9	address2	48	uimassi		87	olaval1		126	langus		165	uncoopsev
        '10	city		49	uimava		88	olades2		127	commlvle	166	wandersev
        '11	state		50	uimatrust	89	olaval2		128	commmode	167	picasev
        '12	zip			51	uimarb		90	olades3		129	commlvlr	168	behavadapt
        '13	sex			52	uimapen		91	olaval3		130	commmodr	169	intakestat
        '14	maidnm		53	uimaint		92	olades4		131	mentfunc	170	detdate
        '15	hphone		54	uimaothr	93	olaval4		132	adapfunc	171	detcode
        '16	wphone		55	incnote		94	olades5		133	mobility	172	svcdate
        '17	marital		56	svbank1		95	olaval5		134	mobassist	173	appdate
        '18 birthday	57	svaccct1	96	propval		135	armhand		174	provision
        '19 bill_id		58	svcosign1	97	vehicval	136	vocaskills	175	classasuit
        '20	bill_code	59	svstmt1		98	plotval		137	adaptdev	176	lastplace
        '21	group1		60	svbal1		99	insval		138	langspok	177	volunteer
        '22	group2		61	svbank2		100	totalasset	139	educalvl	178	visitor_rs
        '23 wphonext	62	svaccct2	101	assetmon	140	social 		179	religion
        '24 countleg	63	svcosign2	102	assetyear	141	transfer	180	relig_note
        '25	county		64	svstmt2		103	mr			142	toilet		181	dayplace
        '26	resp_key	65	svbal2		104	dd			143	eating		182	resprior
        '27	excaseman	66	svbank3		105	pd			144	meal		183	resplace
        '28	location	67	svaccct3	106	care_24hr	145	bathing		184	namerele
        '29	dayprogram	68	svcosign3	107	dsmdiag		146	dressing	185	photoclr
        '30	medicare	69	svstmt3		108	diag		147	grooming	186	legalcomp
        '31	medicaid	70	svbal3		109	allergies	148	selffreq	187	dol_adjuca
        '32	lastpdp		71	chkbank1	110	bloodtype	149	othrfreq	188	treason
        '33	nextpdp		72	chkacct1	111	height		150	destrfreq	189	termdate
        '34	ethnic		73	chkcosign1	112	weight		151	disrfreq	190	discsum
        '35	homewaiver	74	chkstmt1	113	complexton	152	reptfreq 	191	pictureext
        '36	recstsupp	75	chkbal1		114	eyecolor	153	offfreq		192	picfilename
        '37	reppayee	76	chkbank2	115	haircolor	154	wibfreq		193	client_key
        '38	employer	77	chkacct2	116	vision		155	uncoopfreq
        '39	emptype		78	chkcosign2	117	hearing		156	wanderfreq

        Load_Contacts_Data()
        Populate_Supports()
        GetDSM4Diag()
        Load_TeamMbr_Data()
        Load_Meds_Data()
        Load_Assisdev_Data()
        Load_Schedule_Data()

    End Sub
    Private Sub FormatContainer()
        Dim ratio As Double = 0

        With oCliScres
            .GSel1.HasOptions = False
            .GSel1.HasCustom = False
            .GSel2.HasOptions = False
            .GSel2.HasCustom = False
            .GSel3.HasOptions = False
            .GSel3.HasCustom = False
            .GSel4.HasOptions = False
            .GSel4.HasCustom = False
            .GSel5.HasOptions = False
            .GSel5.HasCustom = False
            .GSel6.HasOptions = False
            .GSel6.HasCustom = False
            .GSel7.HasOptions = False
            .GSel7.HasCustom = False

            .cliname_Text1.DataBindings.Add("Text", dsCli, "table.fname")
            .cliname_Text2.DataBindings.Add("Text", dsCli, "table.mname")
            .cliname_Text3.DataBindings.Add("Text", dsCli, "table.lname")
            .Text = .Text & .cliname_Text1.Text.Trim & (" " & .cliname_Text2.Text).TrimEnd & " " & .cliname_Text3.Text.Trim
            .clino_Text.DataBindings.Add("Text", dsCli, "table.clientno")
            .ssn_Text.DataBindings.Add("Text", dsCli, "table.ssn")
            .admiss_Text.DataBindings.Add("Text", dsCli, "table.admitted")  '.ToString.Trim
            .aka_Text.DataBindings.Add("Text", dsCli, "table.aka")
            .address1_Text.DataBindings.Add("Text", dsCli, "table.address")
            .address2_Text.DataBindings.Add("Text", dsCli, "table.address2")
            .city_Text.DataBindings.Add("Text", dsCli, "table.city")
            .state_Combo.DataBindings.Add("Text", dsCli, "table.state")
            .zip_Text.DataBindings.Add("Text", dsCli, "table.zip")
            .sex_Combo.DataBindings.Add("Text", dsCli, "table.sex")
            .maid_Text.DataBindings.Add("Text", dsCli, "table.maidnm")
            .hphone_Text.DataBindings.Add("Text", dsCli, "table.hphone")
            .wphone_Text.DataBindings.Add("Text", dsCli, "table.wphone")
            .Text15.DataBindings.Add("Text", dsCli, "table.wphonext")
            .marital_Combo.DataBindings.Add("Text", dsCli, "table.marital")
            .cli_dob_Text.DataBindings.Add("Text", dsCli, "table.birthday")  '.ToString.Trim
            .PictureFileName.DataBindings.Add("Text", dsCli, "table.picfilename")
            .race_Combo.DataBindings.Add("Text", dsCli, "table.ethnic")
            .Text23.DataBindings.Add("Text", dsCli, "table.bill_id")
            .Text24.DataBindings.Add("Text", dsCli, "table.bill_code")
            .Text25.DataBindings.Add("Text", dsCli, "table.group1")
            .Text26.DataBindings.Add("Text", dsCli, "table.group2")
            .countyleg_Combo.DataBindings.Add("Text", dsCli, "table.countleg")
            .countybirth_Combo.DataBindings.Add("Text", dsCli, "table.county")
            .excaseman_Text.DataBindings.Add("Text", dsCli, "table.excaseman")
            .locat_Combo.DataBindings.Add("Text", dsCli, "table.location")
            .dayprog_Text.DataBindings.Add("Text", dsCli, "table.dayprogram")
            .medicare_Text.DataBindings.Add("Text", dsCli, "table.medicare")
            .medicaid_Text.DataBindings.Add("Text", dsCli, "table.medicaid")
            .lastpdp_Text.DataBindings.Add("Text", dsCli, "table.lastpdp")  '.ToString.Trim
            .nextpdp_Text.DataBindings.Add("Text", dsCli, "table.nextpdp")  '.ToString.Trim
            .Check1.DataBindings.Add("Text", dsCli, "table.is_uscitz")
            .Text4.DataBindings.Add("Text", dsCli, "table.a_num")
            .Text5.DataBindings.Add("Text", dsCli, "table.a_numexpdt") '.ToString.Trim
            .mr_Check.DataBindings.Add("Checked", dsCli, "table.mr")
            .dd_Check.DataBindings.Add("Checked", dsCli, "table.dd")
            .pd_Check.DataBindings.Add("Checked", dsCli, "table.pd")
            .hr24_check.DataBindings.Add("Checked", dsCli, "table.care_24hr")
            .dental_edit.DataBindings.Add("Text", dsCli, "table.dsmdiag")
            .gen_diag_Edit.DataBindings.Add("Text", dsCli, "table.diag")
            .allerg_Edit.DataBindings.Add("Text", dsCli, "table.allergies")
            .height_Text.DataBindings.Add("Text", dsCli, "table.height")
            .weight_Text.DataBindings.Add("Text", dsCli, "table.weight")
            .complexion_Text.DataBindings.Add("Text", dsCli, "table.complexton")
            .eye_color_Combo.DataBindings.Add("Text", dsCli, "table.eyecolor")
            .hair_color_Combo.DataBindings.Add("Text", dsCli, "table.haircolor")
            .vision_Combo.DataBindings.Add("Text", dsCli, "table.vision")
            .hearing_Combo.DataBindings.Add("Text", dsCli, "table.hearing")
            .health_Combo.DataBindings.Add("Text", dsCli, "table.health")
            .seizure_Combo.DataBindings.Add("Text", dsCli, "table.seizure")
            .health_phys_Text.DataBindings.Add("Text", dsCli, "table.physician")
            .blood_type_Combo.DataBindings.Add("Text", dsCli, "table.bloodtype")
            .med_alert_Edit.DataBindings.Add("Text", dsCli, "table.medalert")
            .med_adapt_Edit.DataBindings.Add("Text", dsCli, "table.medadapt")
            .diet_Edit.DataBindings.Add("Text", dsCli, "table.diet")
            .id_marks_Edit.DataBindings.Add("Text", dsCli, "table.idmarks")
            .hurt_self_freq_Combo.DataBindings.Add("Text", dsCli, "table.selffreq")
            .hurt_othr_freq_Combo.DataBindings.Add("Text", dsCli, "table.othrfreq")
            .dest_prop_freq_Combo.DataBindings.Add("Text", dsCli, "table.destrfreq")
            .disr_beh_freq_Combo.DataBindings.Add("Text", dsCli, "table.disrfreq")
            .rept_freq_Combo.DataBindings.Add("Text", dsCli, "table.reptfreq")
            .off_freq_Combo.DataBindings.Add("Text", dsCli, "table.offfreq")
            .wib_freq_Combo.DataBindings.Add("Text", dsCli, "table.wibfreq")
            .uncoop_freq_Combo.DataBindings.Add("Text", dsCli, "table.uncoopfreq")
            .wander_freq_Combo.DataBindings.Add("Text", dsCli, "table.wanderfreq")
            .pica_freq_Combo.DataBindings.Add("Text", dsCli, "table.picafreq")
            .hurt_self__sev_Combo.DataBindings.Add("Text", dsCli, "table.selfsev")
            .hurt_othr_sev_Combo.DataBindings.Add("Text", dsCli, "table.othrsev")
            .dest_prop_sev_Combo.DataBindings.Add("Text", dsCli, "table.destrsev")
            .disr_beh_sev_Combo.DataBindings.Add("Text", dsCli, "table.disrsev")
            .rept_sev_Combo.DataBindings.Add("Text", dsCli, "table.reptsev")
            .off_sev_Combo.DataBindings.Add("Text", dsCli, "table.offsev")
            .wib_sev_Combo.DataBindings.Add("Text", dsCli, "table.wibsev")
            .uncoop_sev_Combo.DataBindings.Add("Text", dsCli, "table.uncoopsev")
            .wander_sev_Combo.DataBindings.Add("Text", dsCli, "table.wandersev")
            .pica_sev_Combo.DataBindings.Add("Text", dsCli, "table.picasev")
            .behavadapt_Text.DataBindings.Add("Text", dsCli, "table.behavadapt")
            .assisdev_Edit.DataBindings.Add("Text", dsCli, "table.assisdev")
            .langus_Text.DataBindings.Add("Text", dsCli, "table.langus")
            .commlvle_Combo.DataBindings.Add("Text", dsCli, "table.commlvle")
            .commmode_Combo.DataBindings.Add("Text", dsCli, "table.commmode")
            .commlvlr_Combo.DataBindings.Add("Text", dsCli, "table.commlvlr")
            .commodr_Combo.DataBindings.Add("Text", dsCli, "table.commmodr")
            .mentfunc_Combo.DataBindings.Add("Text", dsCli, "table.mentfunc")
            .adapfunc_Combo.DataBindings.Add("Text", dsCli, "table.adapfunc")
            .mobility_Combo.DataBindings.Add("Text", dsCli, "table.mobility")
            .mobassist_Combo.DataBindings.Add("Text", dsCli, "table.mobassist")
            .armhand_Combo.DataBindings.Add("Text", dsCli, "table.armhand")
            .vocaskills_Combo.DataBindings.Add("Text", dsCli, "table.vocaskills")
            .adaptdev_Edit.DataBindings.Add("Text", dsCli, "table.adaptdev")
            .langspok_Text.DataBindings.Add("Text", dsCli, "table.langspok")
            .educalvl_Combo.DataBindings.Add("Text", dsCli, "table.educalvl")
            .social_Combo.DataBindings.Add("Text", dsCli, "table.social")
            .transfer_Combo.DataBindings.Add("Text", dsCli, "table.transfer")
            .toilet_Combo.DataBindings.Add("Text", dsCli, "table.toilet")
            .eating_Combo.DataBindings.Add("Text", dsCli, "table.eating")
            .meal_Combo.DataBindings.Add("Text", dsCli, "table.meal")
            .bathing_Combo.DataBindings.Add("Text", dsCli, "table.bathing")
            .dressing_Combo.DataBindings.Add("Text", dsCli, "table.dressing")
            .grooming_Combo.DataBindings.Add("Text", dsCli, "table.grooming")
            .intakstat_Combo.DataBindings.Add("Text", dsCli, "table.intakestat")
            .rep_payee_Combo.DataBindings.Add("Text", dsCli, "table.reppayee")
            .DetDate.DataBindings.Add("Text", dsCli, "table.detdate")
            .detcode_Text.DataBindings.Add("Text", dsCli, "table.detcode")
            .SvcDate.DataBindings.Add("Text", dsCli, "table.svcdate")
            .AppDate.DataBindings.Add("Text", dsCli, "table.appdate")
            .provision_Combo.DataBindings.Add("Text", dsCli, "table.provision")
            .classasuit_Text.DataBindings.Add("Text", dsCli, "table.classasuit")
            .lastplace_Text.DataBindings.Add("Text", dsCli, "table.lastplace")
            .volunteer_Text.DataBindings.Add("Text", dsCli, "table.volunteer")
            .visitor_rs_Edit.DataBindings.Add("Text", dsCli, "table.visitor_rs")
            .religion_Text.DataBindings.Add("Text", dsCli, "table.religion")
            .relig_note_Edit.DataBindings.Add("Text", dsCli, "table.relig_note")
            .dayplace_Text.DataBindings.Add("Text", dsCli, "table.dayplace")
            .resprior_Text.DataBindings.Add("Text", dsCli, "table.resprior")
            .resplace_Text.DataBindings.Add("Text", dsCli, "table.resplace")
            .namerele_Check.DataBindings.Add("Checked", dsCli, "table.namerele")
            .photoclr_Check.DataBindings.Add("Checked", dsCli, "table.photoclr")
            .legalcomp_Check.DataBindings.Add("Checked", dsCli, "table.legalcomp")
            .dol_adjuca.DataBindings.Add("Text", dsCli, "table.dol_adjuca")
            .treason_Edit.DataBindings.Add("Text", dsCli, "table.treason")
            .TermDate.DataBindings.Add("Text", dsCli, "table.termdate")
            .discsum_Edit.DataBindings.Add("Text", dsCli, "table.discsum")

            '.id_marks_Edit.DataBindings.Add(


            If .Check1.CheckState = CheckState.Checked Then
                .Text4.Visible = False
                .Text5.Visible = False
                .Label24.Visible = False
                .Label25.Visible = False
            Else
                .Text4.Visible = True
                .Text5.Visible = True
                .Label24.Visible = True
                .Label25.Visible = True
            End If

            'Dim RowCli As DataRow
            'If dsCli.Tables("Clients").Rows.Count > 0 Then
            '    For Each RowCli In dsCli.Tables("Clients").Rows
            '        .Text = .Text & RowCli("fname").trim & Trim(" " & RowCli("mname").trim) & " " & RowCli("lname").trim
            '        .cliname_Text1.Text = RowCli("fname").trim
            '        .cliname_Text2.Text = RowCli("mname").trim
            '        .cliname_Text3.Text = RowCli("lname").trim
            '        .clino_Text.Text = RowCli("clientno").trim
            '        .ssn_Text.Text = RowCli("ssn").trim
            '        .admiss_Text.Text = RowCli("admitted").ToString.Trim
            '        .aka_Text.Text = RowCli("aka").trim
            '        .address1_Text.Text = RowCli("address").trim
            '        .address2_Text.Text = RowCli("address2").trim
            '        .city_Text.Text = RowCli("city").trim
            '        .state_Combo.Text = RowCli("state").trim
            '        .zip_Text.Text = RowCli("zip").trim
            '        .sex_Combo.Text = RowCli("sex").trim
            '        .maid_Text.Text = RowCli("maidnm").trim
            '        .hphone_Text.Text = RowCli("hphone").trim
            '        .wphone_Text.Text = RowCli("wphone").trim
            '        .Text15.Text = RowCli("wphonext").trim
            '        .marital_Combo.Text = RowCli("marital").trim
            '        .cli_dob_Text.Text = RowCli("birthday").ToString.Trim
            '        .PictureFileNa.Text = RowCli("picfilename").trim
            '        .race_Combo.Text = RowCli("ethnic").trim
            '        .Text23.Text = RowCli("bill_id").trim
            '        .Text24.Text = RowCli("bill_code").trim
            '        .Text25.Text = RowCli("group1").trim
            '        .Text26.Text = RowCli("group2").trim
            '        .ComboBox1.Text = RowCli("countleg").trim
            '        .ComboBox2.Text = RowCli("county").trim
            '        Dim daResp As New OdbcDataAdapter
            '        Dim dsResp As New DataSet
            '        Try
            '            oCmd.CommandText = "SELECT RTRIM(FFIRST)+rtrim(' '+MIDDLE)+rtrim(' '+LLAST) AS RESPFULL FROM STAFF WHERE STAFF_KEY = " & RowCli("resp_key").ToString.Trim
            '            daResp.SelectCommand = oCmd
            '            daResp.Fill(dsResp, "Staff")

            '        Catch ex As Exception
            '            MsgBox("Error: Unable to access Staff table for staff_key = " & RowCli("resp_key").ToString.Trim & "  - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Client Goals")
            '        End Try
            '        Dim RowResp As DataRow
            '        If dsResp.Tables("Staff").Rows.Count > 0 Then
            '            For Each RowResp In dsResp.Tables("Staff").Rows()

            '                .ComboBox3.Text = RowResp("respfull").trim
            '            Next
            '        End If
            '        .HTextBox1.Text = RowCli("excaseman").trim
            '        .ComboBox4.Text = RowCli("location").trim
            '        .HTextBox2.Text = RowCli("dayprogram").trim
            '        .HTextBox3.Text = RowCli("medicare").trim
            '        .HTextBox4.Text = RowCli("medicaid").trim
            '        .HTextBox5.Text = RowCli("lastpdp").ToString.Trim
            '        .HTextBox6.Text = RowCli("nextpdp").ToString.Trim
            '        .Check1.Checked = RowCli("is_uscitz")
            '        If .Check1.CheckState = CheckState.Checked Then
            '            .Text4.Visible = False
            '            .Text5.Visible = False
            '            .Label24.Visible = False
            '            .Label25.Visible = False
            '        Else
            '            .Text4.Visible = True
            '            .Text5.Visible = True
            '            .Label24.Visible = True
            '            .Label25.Visible = True
            '            .Text4.Text = RowCli("a_num").trim
            '            .Text5.Text = RowCli("a_numexpdt").ToString.Trim
            '        End If
            '    Next
            'End If

            'dodefault()
            'with CliScresForm
            '  .icon=progpath+"steps.ico"
            '  if isnull(.dataray[1,33])
            '    .dataray[1,33]=""
            '  endif
            '  if isnull(.dataray[1,32])
            '    .dataray[1,32]=""
            '  endif
            'endwith
            'if not mviewpage1
            '.Visible = True
            'endif
            '*!*	1	clientno	40	hiredate	79	chkstmt2	118	health		157	picafreq
            '*!*	2	ssn			41	hrlyrate	80	chkbal2		119	seizure		158	selfsev
            '*!*	3	admitted	42	costtrans	81	chkbank3	120	physician	159	othrsev
            '*!*	4	fname		43	empnohrs	82	chkacct3	121	medalert	160	destrsev
            '*!*	5	mname		44	paymonth	83	chkcosign3	122	medadapt	161	disrsev
            '*!*	6	lname		45	payamt		84	chkstmt3	123	diet		162	reptsev
            '*!*	7	aka			46	costtools	85	chkbal3		124	idmarks		163	offsev
            '*!*	8	address		47	uimasocsec	86	olades1		125	assisdev	164	wibsev
            '*!*	9	address2	48	uimassi		87	olaval1		126	langus		165	uncoopsev
            '*!*	10	city		49	uimava		88	olades2		127	commlvle	166	wandersev
            '*!*	11	state		50	uimatrust	89	olaval2		128	commmode	167	picasev
            '*!*	12	zip			51	uimarb		90	olades3		129	commlvlr	168	behavadapt
            '*!*	13	sex			52	uimapen		91	olaval3		130	commmodr	169	intakestat
            '*!*	14	maidnm		53	uimaint		92	olades4		131	mentfunc	170	detdate
            '*!*	15	hphone		54	uimaothr	93	olaval4		132	adapfunc	171	detcode
            '*!*	16	wphone		55	incnote		94	olades5		133	mobility	172	svcdate
            '*!*	17	marital		56	svbank1		95	olaval5		134	mobassist	173	appdate
            '*!*	18	birthday	57	svaccct1	96	propval		135	armhand		174	provision
            '*!*	19	bill_id		58	svcosign1	97	vehicval	136	vocaskills	175	classasuit
            '*!*	20	bill_code	59	svstmt1		98	plotval		137	adaptdev	176	lastplace
            '*!*	21	group1		60	svbal1		99	insval		138	langspok	177	volunteer
            '*!*	22	group2		61	svbank2		100	totalasset	139	educalvl	178	visitor_rs
            '*!*	23	wphonext	62	svaccct2	101	assetmon	140	social 		179	religion
            '*!*	24	countleg	63	svcosign2	102	assetyear	141	transfer	180	relig_note
            '*!*	25	county		64	svstmt2		103	mr			142	toilet		181	dayplace
            '*!*	26	resp_key	65	svbal2		104	dd			143	eating		182	resprior
            '*!*	27	excaseman	66	svbank3		105	pd			144	meal		183	resplace
            '*!*	28	location	67	svaccct3	106	care_24hr	145	bathing		184	namerele
            '*!*	29	dayprogram	68	svcosign3	107	dsmdiag		146	dressing	185	photoclr
            '*!*	30	medicare	69	svstmt3		108	diag		147	grooming	186	legalcomp
            '*!*	31	medicaid	70	svbal3		109	allergies	148	selffreq	187	dol_adjuca
            '*!*	32	lastpdp		71	chkbank1	110	bloodtype	149	othrfreq	188	treason
            '*!*	33	nextpdp		72	chkacct1	111	height		150	destrfreq	189	termdate
            '*!*	34	ethnic		73	chkcosign1	112	weight		151	disrfreq	190	discsum
            '*!*	35	homewaiver	74	chkstmt1	113	complexton	152	reptfreq 	191	pictureext
            '*!*	36	recstsupp	75	chkbal1		114	eyecolor	153	offfreq		192	picfilename
            '*!*	37	reppayee	76	chkbank2	115	haircolor	154	wibfreq		193	client_key
            '*!*	38	employer	77	chkacct2	116	vision		155	uncoopfreq
            '*!*	39	emptype		78	chkcosign2	117	hearing		156	wanderfreq

            'Fox code : Pageframe1.page1 init
            Dim helpvect, lablname, labname, labelname As String
            helpvect = "KEYINFO"
            'oCliScres.spellchecker.enabled = False
            'oCliScres.originalvalue=oCliScres.dataray[1,1]
            If mviewpage1 Then
                'cliname_Text1.setfocus = True
                lablname = ReferToCli
                labname = " No."
                labelname = lablname + labname
                .clino_label.Text = labelname
                .caseman_Label.Text = ReferToQMRP
                If "" = ReferToPlan Then
                    .nextpdp_Label.Text = "Next ISP"
                    .lastpdp_Label.Text = "Last ISP"
                Else
                    .nextpdp_Label.Text = "Next " & ReferToPlan.Trim
                    .lastpdp_Label.Text = "Last " & ReferToPlan.Trim
                End If
                If "" = xCaseMan Then
                    .excaseman_Label.Text = "External Case Manager"
                Else
                    .excaseman_Label.Text = xCaseMan.Trim
                End If
                'With oCliScres.pageframe1.page1
                If .sex_Combo.SelectedItem = "Male" Then
                    .maid_Label.Visible = False
                    .maid_Text.Visible = False
                Else
                    .maid_Label.Visible = True
                    .maid_Text.Visible = True
                End If
                If .Check1.Checked = True Then
                    .Label24.Visible = False
                    .Text4.Visible = False
                    .Label25.Visible = False
                    .Text5.Visible = False
                Else
                    .Label24.Visible = True
                    .Text4.Visible = True
                    .Label25.Visible = True
                    .Text5.Visible = True
                End If
                'endwith()
            Else
                oCliScres.Visible = False
            End If
            .Health.Enabled = True
            .Behavior.Enabled = True
            .Skills.Enabled = True
            .SocialWrk.Enabled = True
            .dsm4Diag.Enabled = permitted("DSM4", "SELECT") And permitted("DSM4DIAG", "SELECT") And permitted("ICD9", "SELECT")
            .IncFin.Enabled = True
            .AcctAsset.Enabled = True
            .Supports.Enabled = permitted("ENROLL", "SELECT")
            .Contacts.Enabled = permitted("CONTACTS", "SELECT")
            .TeamMbrs.Enabled = permitted("TEAMMEMB", "SELECT")
            .Meds.Enabled = permitted("MEDS", "SELECT")
            .Sched.Enabled = permitted("SCHEDULE", "SELECT")
            .AssisDev.Enabled = permitted("ASSISDEV", "SELECT")

            key2use = openclikey

            .GSel1.DataGrid.DataSource = ds_Contacts
            .GSel1.DataGrid.DataMember = "Contacts"

            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "Contacts"
            Dim myDataCol1 As New DataGridTextBoxColumn

            ' Copy from green list those fields which will be displayed in the datagrid
            ' 

            FormatGsel("Contacts", .GSel1)

            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Contact"
                    .MappingName = "contact"
                    .Width = (0.97 * oCliScres.GSel1.DataGrid.Width) - 30
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol1)
                oCliScres.GSel1.DataGrid.TableStyles.Add(ts1)
            End With
            .GSel1.DataGrid.CaptionVisible = False

            'Freshen_Contacts_textboxes(ds_Contacts)
            .contact_Text.DataBindings.Add("Text", ds_Contacts, "Contacts.contact") '  0. contact, 
            .fam_contacts_address_Text.DataBindings.Add("Text", ds_Contacts, "Contacts.address") '  1. address
            .fam_contacts_address2_Text.DataBindings.Add("Text", ds_Contacts, "Contacts.address2") '  2. address2, 
            .fam_contacts_city_Text.DataBindings.Add("Text", ds_Contacts, "Contacts.city") '  3. city, 
            .fam_contacts_state_Combo.DataBindings.Add("Text", ds_Contacts, "Contacts.state") '  4. state, 
            .fam_contacts_zip_Text.DataBindings.Add("Text", ds_Contacts, "Contacts.zip") '  5. zip, 
            .fam_contacts_ssn_Text.DataBindings.Add("Text", ds_Contacts, "Contacts.ssn") '  6. ssn, 
            .guardian_Check.DataBindings.Add("Checked", ds_Contacts, "Contacts.guardian") '  7. guardian, 
            .emergency_Check.DataBindings.Add("Checked", ds_Contacts, "Contacts.emergency") '  8. emergency, 
            .fam_contacts_hphone_Text.DataBindings.Add("Text", ds_Contacts, "Contacts.hphone") '  9. hphone, 
            .fam_contacts_wphone_Text.DataBindings.Add("Text", ds_Contacts, "Contacts.wphone") ' 10. wphone, 
            .relation_Pickfly.DataBindings.Add("Text", ds_Contacts, "Contacts.relation") ' 11. relation, 
            .fam_contacts_dob_Text.DataBindings.Add("Text", ds_Contacts, "Contacts.dob") ' 12. dob, 
            .fam_contacts_notes_Edit.DataBindings.Add("Text", ds_Contacts, "Contacts.notes") ' 13. notes, 
            .nextofkin_Check.DataBindings.Add("Checked", ds_Contacts, "Contacts.nxtofkin") ' 14. nxtofkin, 
            .fam_contacts_pager_Text.DataBindings.Add("Text", ds_Contacts, "Contacts.pager") ' 15. pager, 
            ' 16. client_key,
            .fam_contacts_cellphone_text.DataBindings.Add("Text", ds_Contacts, "Contacts.cellphone") ' 17. cellphone,
            .fam_contacts_email_text.DataBindings.Add("Text", ds_Contacts, "Contacts.email") ' 18. email,
            .contact_method_combo.DataBindings.Add("Text", ds_Contacts, "Contacts.contactmethod") ' 19. contactmethod,
            .grdntype_combo.DataBindings.Add("Text", ds_Contacts, "Contacts.gdntypedesc") ' 20. gdntypedesc,
            .DateTimePicker1.DataBindings.Add("Value", ds_Contacts, "Contacts.gdnapptdate") ' 21. gdnapptdate,
            .selseq_Text.DataBindings.Add("Text", ds_Contacts, "Contacts.selseqno") ' 22. selseqno,
            .guardiantypecode_text.DataBindings.Add("Text", ds_Contacts, "Contacts.gdntype") ' 23. gdntype,
            .DateTimePicker2.DataBindings.Add("Value", ds_Contacts, "Contacts.gdnexpdate") ' 24. gdnexpdate,
            ' 25. contac_key
            Contacts_Enabler(False)

            .GSel2.DataGrid.DataSource = dsSupports
            .GSel2.DataGrid.DataMember = "Supports"

            FormatGsel("enroll", .GSel2)


            ' Add a new DataColumn to the DataTable.
            Dim ts2 As New DataGridTableStyle
            ts2.MappingName = "Supports"
            Dim myDataCol2 As New DataGridTextBoxColumn
            myDataCol2.HeaderText = "Title"
            myDataCol2.MappingName = "title"
            myDataCol2.Width = (0.97 * .GSel2.DataGrid.Width) - 30 'Subtract the width of the pointer col
            ts2.GridColumnStyles.Add(myDataCol2)
            Dim myDataCol4 As New DataGridTextBoxColumn
            ts2.GridColumnStyles.Add(myDataCol4)
            .GSel2.DataGrid.TableStyles.Add(ts2)



            'Freshen_Supports_textboxes(dsSupports)
            .title_Text.DataBindings.Add("Text", dsSupports, "Supports.title") '0.  title, 
            .subtitle_Text.DataBindings.Add("Text", dsSupports, "Supports.subtitle")
            .provider_Combo.DataBindings.Add("Text", dsSupports, "Supports.provider") '1.  provider, 
            .supp_start.DataBindings.Add("Value", dsSupports, "Supports.start") '2.  start, 
            .supp_endd.DataBindings.Add("Value", dsSupports, "Supports.endd") '3.  endd, 
            .ru_Combo.DataBindings.Add("Text", dsSupports, "Supports.ru") '4.  ru, 
            .progloc_Combo.DataBindings.Add("Text", dsSupports, "Supports.progloc") '5.  progloc, 
            .reascomp_Text.DataBindings.Add("Text", dsSupports, "Supports.reascomp") '6.  reascomp, 
            .status_Combo.DataBindings.Add("Text", dsSupports, "Supports.status") '7.  status, 
            .progtype_Combo.DataBindings.Add("Text", dsSupports, "Supports.progtype") '8.  progtype, 
            .code1_contact_Text.DataBindings.Add("Text", dsSupports, "Supports.code1") '9.  code1, 
            .code2_phone_Text.DataBindings.Add("Text", dsSupports, "Supports.code2") '10. code2, 
            .code3_othrinfo_Text.DataBindings.Add("Text", dsSupports, "Supports.code3") '11. code3, 
            .supp_notes_Edit.DataBindings.Add("Text", dsSupports, "Supports.notes") '12. notes, 
            '13. enroll.resp_key, 
            '14. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,
            .supp_resp_Combo.DataSource = AllStaffTable
            .supp_resp_Combo.DisplayMember = "StaffName"
            .supp_resp_Combo.ValueMember = "StaffKey"
            '.soResponsible.DataSource = AllStaffTable
            '.soResponsible.DisplayMember = "StaffName"
            '.soResponsible.ValueMember = "StaffKey"
            '15. enroll_key
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            suppEnabler(False)

            .GSel3.DataGrid.DataSource = dsDSM4Diag
            .GSel3.DataGrid.DataMember = "DSM4Diag"

            FormatGsel("DSM4Diag", .GSel3)

            .GSel3.DataGrid.SetDataBinding(dsDSM4Diag, "DSM4Diag")
            '.GSel3.DataGrid.DataSource = dsDSM4Diag
            Dim ts3 As New DataGridTableStyle
            ts3.MappingName = "DSM4Diag"
            Dim myDataCol5 As New DataGridTextBoxColumn
            myDataCol5.HeaderText = "DSM4Diag"
            myDataCol5.MappingName = "DSM4Diag"
            myDataCol5.Width = (0.97 * .GSel3.DataGrid.Width) - 30 'Subtract the width of the pointer col
            ts3.GridColumnStyles.Add(myDataCol5)
            Dim myDataCol6 As New DataGridTextBoxColumn
            ts3.GridColumnStyles.Add(myDataCol6)
            .GSel3.DataGrid.TableStyles.Add(ts3)
            Freshen_DSM_textboxes(dsDSM4Diag)
            '0. datename(month,as_date)+' '+datename(day,as_date)+', '+datename(year,as_date) as as_date, 
            '1. dsm4axis1, 
            '2. dsm4axis2, 
            '3. dsm4axis3, 
            '4. dsm4axis4, 
            '5. dsm4axis5, 
            '6. dsm4sofa, 
            '7. dsm4_key()
            .HTextBox1.DataBindings.Add("Text", dsDSM4Diag, "DSM4Diag.dsm4axis1")
            .HTextBox2.DataBindings.Add("Text", dsDSM4Diag, "DSM4Diag.dsm4axis2")
            .HTextBox3.DataBindings.Add("Text", dsDSM4Diag, "DSM4Diag.dsm4axis3")
            .HTextBox4.DataBindings.Add("Text", dsDSM4Diag, "DSM4Diag.dsm4axis4")
            .Spinner1.DataBindings.Add("Text", dsDSM4Diag, "DSM4Diag.dsm4axis5")
            .Spinner2.DataBindings.Add("Text", dsDSM4Diag, "DSM4Diag.dsm4sofa")

            .GSel4.DataGrid.DataSource = ds_TeamMbr
            .GSel4.DataGrid.DataMember = "TeamMbr"

            FormatGsel("teammemb", .GSel4)


            Dim ts4 As New DataGridTableStyle
            ts4.MappingName = "TeamMbr"
            Dim myDataCol11 As New DataGridTextBoxColumn

            ' 0. substring(rtrim(contacts.contact)+space(35),1,35) as fullname,

            With ts4.GridColumnStyles
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Team Members"
                    .MappingName = "fullname"
                    .Width = (0.97 * oCliScres.GSel4.DataGrid.Width) - 30 'Subtract the width of the pointer col
                    .NullText = String.Empty
                End With

                ts4.GridColumnStyles.Add(myDataCol11)
                oCliScres.GSel4.DataGrid.TableStyles.Add(ts4)
            End With
            .GSel4.DataGrid.CaptionVisible = False

            TeamMbr_Enabler(False)

            ' 0. substring(rtrim(contacts.contact)+space(35),1,35) as fullname,
            ' 1. contacts.contact,
            ' 2. space(16) as llast,
            ' 3. space(16) as ffirst,
            ' 4. space(16) as middle,
            .tmbr_role_Text.DataBindings.Add("Text", ds_TeamMbr, "TeamMbr.fullname") ' 5. substring(contacts.relation+space(32),1,32) as role, 
            .tmbr_address_Text.DataBindings.Add("Text", ds_TeamMbr, "TeamMbr.address") ' 6. Contacts.address, 
            .tmbr_address2_Text.DataBindings.Add("Text", ds_TeamMbr, "TeamMbr.address2") ' 7. Contacts.address2,
            .tmbr_city_Text.DataBindings.Add("Text", ds_TeamMbr, "TeamMbr.city") ' 8. contacts.city,
            .tmbr_state_combo.DataBindings.Add("Text", ds_TeamMbr, "TeamMbr.state") ' 9. contacts.state,
            .tmbr_zip_Text.DataBindings.Add("Text", ds_TeamMbr, "TeamMbr.zip") '10. contacts.zip,
            .tmbr_phone_Text.DataBindings.Add("Text", ds_TeamMbr, "TeamMbr.phone") '11. contacts.hphone as phone,
            .isp_Check1.DataBindings.Add("Checked", ds_TeamMbr, "TeamMbr.otherimpor") '12. otherimpor,
            '13. teammemb.staff_key,
            '14. teammemb.contac_key,
            '15. teammemb.team_key 

            .GSel5.DataGrid.DataSource = ds_Meds
            .GSel5.DataGrid.DataMember = "Meds"

            FormatGsel("Meds", .GSel5)

            Dim ts5 As New DataGridTableStyle
            ts5.MappingName = "Meds"
            Dim myDataCol12 As New DataGridTextBoxColumn

            ' 0. medicine,

            With ts5.GridColumnStyles
                ts5.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Medicine"
                    .MappingName = "medicine"
                    .Width = (0.97 * oCliScres.GSel5.DataGrid.Width) - 30 'Subtract the width of the pointer col
                    .NullText = String.Empty
                End With

                'Repeat the following block for each column to be displayed in the datagrid

                'ts5.GridColumnStyles.Add(New DataGridTextBoxColumn)
                'With .Item(1)                              'Remember to change the Item number!!
                '    .HeaderText = "Objective Title"
                '    .MappingName = "title"
                '    .Width = 0.4 * .DataGrid5.Width  '50 '.DataGrid5.Width
                '    .NullText = String.Empty
                'End With

                ts5.GridColumnStyles.Add(myDataCol12)
                oCliScres.GSel5.DataGrid.TableStyles.Add(ts5)
            End With
            .GSel5.DataGrid.CaptionVisible = False


            Meds_Enabler(False)


            .medicine_Combo.DataBindings.Add("Text", ds_Meds, "Meds.medicine") ' 0. medicine,
            .med_start.DataBindings.Add("Value", ds_Meds, "Meds.start") ' 1. start,
            .med_endd.DataBindings.Add("Value", ds_Meds, "Meds.endd") ' 2. endd,
            .med_freq_Combo.DataBindings.Add("Text", ds_Meds, "Meds.freq") ' 3. freq,
            .route_Combo.DataBindings.Add("Text", ds_Meds, "Meds.route") ' 4. route,
            .dosage_Combo.DataBindings.Add("Text", ds_Meds, "Meds.dosage") ' 5. dosage,
            .md_Text.DataBindings.Add("Text", ds_Meds, "Meds.mdprescrib") ' 6. mdprescrib,
            .psych_Check.DataBindings.Add("Checked", ds_Meds, "Meds.psychotrop") ' 7. psychotrop,
            .mdphone_Text.DataBindings.Add("Text", ds_Meds, "Meds.mdphone") ' 8. mdphone,
            .mdfax_Text.DataBindings.Add("Text", ds_Meds, "Meds.mdfax") ' 9. mdfax,
            .precount_Text.DataBindings.Add("Value", ds_Meds, "Meds.precount") '10. precount,
            .lastcount_Text.DataBindings.Add("Value", ds_Meds, "Meds.lastcount") '11. lastcount,
            .count_date.DataBindings.Add("Value", ds_Meds, "Meds.countdate") '12. countdate,
            .generic_Combo.DataBindings.Add("Text", ds_Meds, "Meds.generic") '13. generic,
            .timeday_Text.DataBindings.Add("Text", ds_Meds, "Meds.timeday") '14. timeday,
            .reason4_Edit.DataBindings.Add("Text", ds_Meds, "Meds.reason4") '15. reason4,
            .seffects_Edit.DataBindings.Add("Text", ds_Meds, "Meds.seffects") '16. seffects,
            .med_notes_Edit.DataBindings.Add("Text", ds_Meds, "Meds.notes") '17. notes,
            .antidepres_check.DataBindings.Add("Checked", ds_Meds, "Meds.antidepress") '18. antidepress,
            '19. client_key,
            '20. meds_key 

            .GSel6.DataGrid.DataSource = ds_Assisdev
            .GSel6.DataGrid.DataMember = "Assisdev"

            FormatGsel("Assisdev", .GSel6)

            Dim ts6 As New DataGridTableStyle
            ts6.MappingName = "Assisdev"
            Dim myDataCol13 As New DataGridTextBoxColumn

            '0. devicetype, 

            With ts6.GridColumnStyles
                ts6.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Assistive Device"
                    .MappingName = "devicetype"
                    .Width = (0.97 * oCliScres.GSel6.DataGrid.Width) - 30 'Subtract the width of the pointer col
                    .NullText = String.Empty
                End With

                ts6.GridColumnStyles.Add(myDataCol13)
                oCliScres.GSel6.DataGrid.TableStyles.Add(ts6)
            End With
            .GSel6.DataGrid.CaptionVisible = False


            Assisdev_Enabler(False)

            .devicetype_Text.DataBindings.Add("Text", ds_Assisdev, "Assisdev.devicetype") '0. devicetype, 
            .domain_Combo.DataBindings.Add("Text", ds_Assisdev, "Assisdev.domainn") '1. domainn, 
            .namenumber_Text.DataBindings.Add("Text", ds_Assisdev, "Assisdev.namenumber") '2. namenumber, 
            .replacelife_Text.DataBindings.Add("Text", ds_Assisdev, "Assisdev.replaclife") '3. replaclife, 
            .maintype_Text.DataBindings.Add("Text", ds_Assisdev, "Assisdev.mainttype") '4. mainttype, 
            .maintsched_Text.DataBindings.Add("Text", ds_Assisdev, "Assisdev.maintsched") '5. maintsched, 
            .how2get1_Edit.DataBindings.Add("Text", ds_Assisdev, "Assisdev.how2get1") '6. how2get1, 
            .Combo3.DataBindings.Add("Text", ds_Assisdev, "Assisdev.status") '7. status, 
            '8. assisdev_key()

            .GSel7.DataGrid.DataSource = ds_Schedule
            .GSel7.DataGrid.DataMember = "Schedule"

            FormatGsel("Schedule", .GSel7)

            Dim ts7 As New DataGridTableStyle
            ts7.MappingName = "Schedule"
            Dim myDataCol14 As New DataGridTextBoxColumn

            ' 0. objectiv.objno, 
            ' 1. schedule.progtitle, 

            With ts7.GridColumnStyles
                ts7.GridColumnStyles.Add(New DataGridTextBoxColumn)
                Dim iCol1Width As Integer = 0.15 * oCliScres.GSel7.DataGrid.Width
                Dim iCol2Width As Integer = (0.82 * oCliScres.GSel7.DataGrid.Width) - 30
                With .Item(0)
                    .HeaderText = "Obj #"
                    .MappingName = "objno"
                    .Width = iCol1Width
                    .NullText = String.Empty
                End With
                ts7.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Title"
                    .MappingName = "progtitle"
                    .Width = iCol2Width
                    .NullText = String.Empty
                End With
                ts7.GridColumnStyles.Add(myDataCol14)
                oCliScres.GSel7.DataGrid.TableStyles.Add(ts7)
            End With
            .GSel7.DataGrid.CaptionVisible = False



            Schedule_Enabler(False)
            .objno_Combo.DataBindings.Add("Text", ds_Schedule, "Schedule.objno") ' 0. objectiv.objno, 
            .progtitle_Text.DataBindings.Add("Text", ds_Schedule, "Schedule.progtitle") ' 1. schedule.progtitle, 
            ' 2. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle AS resfull, 
            .location_Combo.DataBindings.Add("Text", ds_Schedule, "Schedule.location") ' 3. schedule.location, 
            .time_Text.DataBindings.Add("Value", ds_Schedule, "Schedule.t_time") ' 4. ttime, 
            .sched_Spinner1.DataBindings.Add("Value", ds_Schedule, "Schedule.durationhr") ' 5. durationhr, 
            .sched_Spinner2.DataBindings.Add("Value", ds_Schedule, "Schedule.durationmn") ' 6. durationmn, 
            .mon_CheckBox1.DataBindings.Add("Checked", ds_Schedule, "Schedule.monday") ' 7. monday, 
            .tues_CheckBox2.DataBindings.Add("Checked", ds_Schedule, "Schedule.tuesday") ' 8. tuesday, 
            .wed_CheckBox3.DataBindings.Add("Checked", ds_Schedule, "Schedule.wednesday") ' 9. wednesday, 
            .thur_checkbox4.DataBindings.Add("Checked", ds_Schedule, "Schedule.thursday") '10. thursday, 
            .fri_CheckBox5.DataBindings.Add("Checked", ds_Schedule, "Schedule.friday") '11. friday, 
            .sat_CheckBox6.DataBindings.Add("Checked", ds_Schedule, "Schedule.saturday") '12. saturday, 
            .sun_CheckBox7.DataBindings.Add("Checked", ds_Schedule, "Schedule.sunday") '13. sunday, 
            .rmon_CheckBox8.DataBindings.Add("Checked", ds_Schedule, "Schedule.rmonday") '14. rmonday,
            .rtues_CheckBox9.DataBindings.Add("Checked", ds_Schedule, "Schedule.rtuesday") '15. rtuesday, 
            .rwed_CheckBox10.DataBindings.Add("Checked", ds_Schedule, "Schedule.rwednesday") '16. rwednesday, 
            .rthur_CheckBox11.DataBindings.Add("Checked", ds_Schedule, "Schedule.rthursday") '17. rthursday, 
            .rfri_CheckBox12.DataBindings.Add("Checked", ds_Schedule, "Schedule.rfriday") '18. rfriday, 
            .rsat_CheckBox13.DataBindings.Add("Checked", ds_Schedule, "Schedule.rsaturday") '19. rsaturday, 
            .rsun_CheckBox14.DataBindings.Add("Checked", ds_Schedule, "Schedule.rsunday") '20. rsunday, 
            '21. recorddata, 
            .do_Text.DataBindings.Add("Text", ds_Schedule, "Schedule.anytime") '22. anytime, 
            .do_Combo.DataBindings.Add("Text", ds_Schedule, "Schedule.anyper") '23. anyper, 
            .record_Text.DataBindings.Add("Text", ds_Schedule, "Schedule.ranytime") '24. ranytime, 
            .record_Combo.DataBindings.Add("Text", ds_Schedule, "Schedule.ranyper") '25. ranyper, 
            '26. schedule.resp_key, 
            .resp_Combo.DataSource = AllStaffTable
            .resp_Combo.DisplayMember = "StaffName"
            .resp_Combo.ValueMember = "StaffKey"
            '27. schedule.obj_key, 
            '28. sched_key 




        End With

    End Sub

    'Private Sub FormatGsel(ByRef cTable As String, ByRef GC As GSel)
    '    'Define Local Variables
    '    '----------------------
    '    Dim ButtonCount As Integer = 0
    '    Dim ratio As Double = 0.0

    '    With GC
    '        'Determine the number of Buttons the Gsel has
    '        '--------------------------------------------
    '        If .HasInsert Then
    '            ButtonCount = ButtonCount + 1
    '        End If
    '        If .HasEdit Then
    '            ButtonCount = ButtonCount + 1
    '        End If
    '        If .HasDelete Then
    '            ButtonCount = ButtonCount + 1
    '        End If
    '        If .HasOptions Then
    '            ButtonCount = ButtonCount + 1
    '        End If
    '        If .HasCustom Then
    '            ButtonCount = ButtonCount + 1
    '        End If

    '        'Define the size of the various Gsel controls
    '        '--------------------------------------------
    '        .DataGrid.Width = GC.Width - 4 '1
    '        .DataGrid.Height = GC.Height - (.gInsert.Height + 5)
    '        .gInsert.Top = .DataGrid.Top + .DataGrid.Height
    '        .gEdit.Top = .DataGrid.Top + .DataGrid.Height
    '        .gDelete.Top = .DataGrid.Top + .DataGrid.Height
    '        .gOptions.Top = .DataGrid.Top + .DataGrid.Height
    '        .gCustom.Top = .DataGrid.Top + .DataGrid.Height
    '        .gOK.Top = .DataGrid.Top + .DataGrid.Height
    '        .gCancel.Top = .DataGrid.Top + .DataGrid.Height
    '        ratio = (100 / ButtonCount) * 0.01
    '        If .HasInsert Then
    '            .gInsert.Width = .DataGrid.Width * ratio
    '            .gInsert.Left = .DataGrid.Left
    '            If .HasEdit Then
    '                .gEdit.Width = .DataGrid.Width * ratio
    '                .gEdit.Left = .gInsert.Left + .gInsert.Width
    '                If .HasDelete Then
    '                    .gDelete.Width = .DataGrid.Width * ratio
    '                    .gDelete.Left = .gEdit.Left + .gEdit.Width
    '                    If .HasOptions Then
    '                        .gOptions.Width = .DataGrid.Width * ratio
    '                        .gOptions.Left = .gDelete.Left + .gDelete.Width
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gOptions.Left + .gOptions.Width
    '                        End If
    '                    Else
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gDelete.Left + .gDelete.Width
    '                        End If
    '                    End If
    '                Else
    '                    If .HasOptions Then
    '                        .gOptions.Width = .DataGrid.Width * ratio
    '                        .gOptions.Left = .gEdit.Left + .gEdit.Width
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gOptions.Left + .gOptions.Width
    '                        End If
    '                    Else
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gEdit.Left + .gEdit.Width
    '                        End If
    '                    End If
    '                End If
    '            Else
    '                If .HasDelete Then
    '                    .gDelete.Width = .DataGrid.Width * ratio
    '                    .gDelete.Left = .gInsert.Left + .gInsert.Width
    '                    If .HasOptions Then
    '                        .gOptions.Width = .DataGrid.Width * ratio
    '                        .gOptions.Left = .gDelete.Left + .gDelete.Width
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gOptions.Left + .gOptions.Width
    '                        End If
    '                    Else
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gDelete.Left + .gDelete.Width
    '                        End If
    '                    End If
    '                Else
    '                    If .HasOptions Then
    '                        .gOptions.Width = .DataGrid.Width * ratio
    '                        .gOptions.Left = .gInsert.Left + .gInsert.Width
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gOptions.Left + .gOptions.Width
    '                        End If
    '                    Else
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gInsert.Left + .gInsert.Width
    '                        End If
    '                    End If
    '                End If
    '            End If
    '        Else
    '            If .HasEdit Then
    '                .gEdit.Width = .DataGrid.Width * ratio
    '                .gEdit.Left = .DataGrid.Left
    '                If .HasDelete Then
    '                    .gDelete.Width = .DataGrid.Width * ratio
    '                    .gDelete.Left = .gEdit.Left + .gEdit.Width
    '                    If .HasOptions Then
    '                        .gOptions.Width = .DataGrid.Width * ratio
    '                        .gOptions.Left = .gDelete.Left + .gDelete.Width
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gOptions.Left + .gOptions.Width
    '                        End If
    '                    Else
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gDelete.Left + .gDelete.Width
    '                        End If
    '                    End If
    '                Else
    '                    If .HasOptions Then
    '                        .gOptions.Width = .DataGrid.Width * ratio
    '                        .gOptions.Left = .gEdit.Left + .gEdit.Width
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gOptions.Left + .gOptions.Width
    '                        End If
    '                    Else
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gEdit.Left + .gEdit.Width
    '                        End If
    '                    End If
    '                End If
    '            Else
    '                If .HasDelete Then
    '                    .gDelete.Width = .DataGrid.Width * ratio
    '                    .gDelete.Left = .DataGrid.Left
    '                    If .HasOptions Then
    '                        .gOptions.Width = .DataGrid.Width * ratio
    '                        .gOptions.Left = .gDelete.Left + .gDelete.Width
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gOptions.Left + .gOptions.Width
    '                        End If
    '                    Else
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gDelete.Left + .gDelete.Width
    '                        End If
    '                    End If
    '                Else
    '                    If .HasOptions Then
    '                        .gOptions.Width = .DataGrid.Width * ratio
    '                        .gOptions.Left = .DataGrid.Left
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .gOptions.Left + .gOptions.Width
    '                        End If
    '                    Else
    '                        If .HasCustom Then
    '                            .gCustom.Width = .DataGrid.Width * ratio
    '                            .gCustom.Left = .DataGrid.Left
    '                        End If
    '                    End If
    '                End If
    '            End If
    '        End If
    '        .gOK.Width = .DataGrid.Width * 0.5
    '        .gCancel.Width = .gOK.Width
    '        .gOK.Left = .DataGrid.Left
    '        .gCancel.Left = .gOK.Left + .gOK.Width
    '        .gInsert.Visible = .HasInsert
    '        .gEdit.Visible = .HasEdit
    '        .gDelete.Visible = .HasDelete
    '        .gOptions.Visible = .HasOptions
    '        .gCustom.Visible = .HasCustom
    '        .gOK.Visible = False
    '        .gCancel.Visible = False
    '        .gInsert.Enabled = permitted(cTable, "Insert")
    '        .gEdit.Enabled = permitted(cTable, "Update")
    '        .gDelete.Enabled = permitted(cTable, "Delete")
    '    End With
    'End Sub

    Private Sub LoadPicklists()
        Dim daPkList As New OdbcDataAdapter
        Dim dsPkList As New DataSet
        Dim I As Integer

        'RebuildPicklists()
        With oCliScres
            For I = 0 To allcounty.GetUpperBound(0)
                .countyleg_Combo.Items.Add(allcounty(I).trim)
                .countybirth_Combo.Items.Add(allcounty(I).trim)
                .ru_Combo.Items.Add(allcounty(I).trim)
            Next
            .countyleg_Combo.SelectedIndex = 0
            .countybirth_Combo.SelectedIndex = 0
            .ru_Combo.SelectedIndex = 0

            AllStaffTable.Columns.Add("StaffName")
            AllStaffTable.Columns.Add("StaffKey")
            Dim r As Integer
            For r = 0 To allStaff.GetUpperBound(0)
                AllStaffTable.Rows.Add(New Object() {allStaff(r).StaffName, allStaff(r).StaffKey})
            Next

            For I = 0 To allStaff.GetUpperBound(0)
                '            .supp_resp_Combo.Items.Add(allStaff(I).StaffName)
                .caseman_Combo.Items.Add(allStaff(I).StaffName)
            Next
            '        .supp_resp_Combo.SelectedIndex = 0
            .caseman_Combo.SelectedIndex = 0

            For I = 0 To allState.GetUpperBound(0)
                .state_Combo.Items.Add(allState(I).trim)
                .fam_contacts_state_Combo.Items.Add(allState(0).trim)
            Next
            .state_Combo.SelectedIndex = 0
            .fam_contacts_state_Combo.SelectedIndex = 0

            .sex_Combo.Items.Add("Female")
            .sex_Combo.Items.Add("Male")
            .sex_Combo.SelectedIndex = 0

            For I = 0 To marry.GetUpperBound(0)
                .marital_Combo.Items.Add(marry(I).trim)
            Next
            .marital_Combo.SelectedIndex = 0

            For I = 0 To race.GetUpperBound(0)
                .race_Combo.Items.Add(race(I).trim)
            Next
            .race_Combo.SelectedIndex = 0

            For I = 0 To allprov.GetUpperBound(0)
                .provider_Combo.Items.Add(allprov(I).trim)
            Next
            .provider_Combo.SelectedIndex = 0

            For I = 0 To enrollprogloc.GetUpperBound(0)
                .progloc_Combo.Items.Add(enrollprogloc(I).trim)
            Next
            .progloc_Combo.SelectedIndex = 0

            For I = 0 To clients_location.GetUpperBound(0)
                .locat_Combo.Items.Add(clients_location(I).trim)
            Next
            .locat_Combo.SelectedIndex = 0

            For I = 0 To enroll_status.GetUpperBound(0)
                .status_Combo.Items.Add(enroll_status(I).trim)
            Next
            .status_Combo.SelectedIndex = 0

            For I = 0 To clients_eyecolor.GetUpperBound(0)
                .eye_color_Combo.Items.Add(clients_eyecolor(I).trim)
            Next
            .eye_color_Combo.SelectedIndex = 0

            For I = 0 To clients_vision.GetUpperBound(0)
                .vision_Combo.Items.Add(clients_vision(I).trim)
            Next
            .vision_Combo.SelectedIndex = 0

            For I = 0 To clients_haircolor.GetUpperBound(0)
                .hair_color_Combo.Items.Add(clients_haircolor(I).trim)
            Next
            .hair_color_Combo.SelectedIndex = 0

            For I = 0 To clients_hearing.GetUpperBound(0)
                .hearing_Combo.Items.Add(clients_hearing(I).trim)
            Next
            .hearing_Combo.SelectedIndex = 0

            For I = 0 To clients_health.GetUpperBound(0)
                .health_Combo.Items.Add(clients_health(I).trim)
            Next
            .health_Combo.SelectedIndex = 0

            For I = 0 To clients_seizure.GetUpperBound(0)
                .seizure_Combo.Items.Add(clients_seizure(I).trim)
            Next
            .seizure_Combo.SelectedIndex = 0

            For I = 0 To clients_bloodtype.GetUpperBound(0)
                .blood_type_Combo.Items.Add(clients_bloodtype(I).trim)
            Next
            .blood_type_Combo.SelectedIndex = 0

            oCmd.CommandText = "SELECT LOCATION, LONGTITLE, HTB, FIELDD, ITEM, PIKNAME_KEY, PIKLIST_KEY FROM PIKLIST WHERE FIELDD = 'CLIENTS.RELATION' ORDER BY ORDR, ITEM"
            daPkList.SelectCommand = oCmd
            Try
                daPkList.Fill(dsPkList, "PkList")
            Catch ex As Exception
                MsgBox("Error: Unable to select from PIKLIST table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PIKLIST")
            End Try
            If dsPkList.Tables("PkList").Rows.Count > 0 Then
                Dim RowPkList As DataRow
                For Each RowPkList In dsPkList.Tables("PkList").Rows
                    .relation_Pickfly.Items.Add(RowPkList("item").trim)
                Next
                .relation_Pickfly.SelectedIndex = 0
            End If

            For I = 0 To bfrequency.GetUpperBound(0)
                .hurt_self_freq_Combo.Items.Add(bfrequency(I).trim)
                .hurt_othr_freq_Combo.Items.Add(bfrequency(I).trim)
                .dest_prop_freq_Combo.Items.Add(bfrequency(I).trim)
                .disr_beh_freq_Combo.Items.Add(bfrequency(I).trim)
                .rept_freq_Combo.Items.Add(bfrequency(I).trim)
                .off_freq_Combo.Items.Add(bfrequency(I).trim)
                .wib_freq_Combo.Items.Add(bfrequency(I).trim)
                .uncoop_freq_Combo.Items.Add(bfrequency(I).trim)
                .wander_freq_Combo.Items.Add(bfrequency(I).trim)
                .pica_freq_Combo.Items.Add(bfrequency(I).trim)
            Next
            .hurt_self_freq_Combo.SelectedIndex = 0
            .hurt_othr_freq_Combo.SelectedIndex = 0
            .dest_prop_freq_Combo.SelectedIndex = 0
            .disr_beh_freq_Combo.SelectedIndex = 0
            .rept_freq_Combo.SelectedIndex = 0
            .off_freq_Combo.SelectedIndex = 0
            .wib_freq_Combo.SelectedIndex = 0
            .uncoop_freq_Combo.SelectedIndex = 0
            .wander_freq_Combo.SelectedIndex = 0
            .pica_freq_Combo.SelectedIndex = 0

            For I = 0 To bseverity.GetUpperBound(0)
                .hurt_self__sev_Combo.Items.Add(bseverity(I).trim)
                .hurt_othr_sev_Combo.Items.Add(bseverity(I).trim)
                .dest_prop_sev_Combo.Items.Add(bseverity(I).trim)
                .disr_beh_sev_Combo.Items.Add(bseverity(I).trim)
                .rept_sev_Combo.Items.Add(bseverity(I).trim)
                .off_sev_Combo.Items.Add(bseverity(I).trim)
                .wib_sev_Combo.Items.Add(bseverity(I).trim)
                .uncoop_sev_Combo.Items.Add(bseverity(I).trim)
                .wander_sev_Combo.Items.Add(bseverity(I).trim)
                .pica_sev_Combo.Items.Add(bseverity(I).trim)
            Next
            .hurt_self__sev_Combo.SelectedIndex = 0
            .hurt_othr_sev_Combo.SelectedIndex = 0
            .dest_prop_sev_Combo.SelectedIndex = 0
            .disr_beh_sev_Combo.SelectedIndex = 0
            .rept_sev_Combo.SelectedIndex = 0
            .off_sev_Combo.SelectedIndex = 0
            .wib_sev_Combo.SelectedIndex = 0
            .uncoop_sev_Combo.SelectedIndex = 0
            .wander_sev_Combo.SelectedIndex = 0
            .pica_sev_Combo.SelectedIndex = 0

            For I = 0 To language.GetUpperBound(0)
                .langus_Text.Items.Add(language(I).trim)
                .langspok_Text.Items.Add(language(I).trim)
            Next
            .langus_Text.SelectedIndex = 0
            .langspok_Text.SelectedIndex = 0

            For I = 0 To clients_commlvle.GetUpperBound(0)
                .commlvle_Combo.Items.Add(clients_commlvle(I).trim)
            Next
            .commlvle_Combo.SelectedIndex = 0

            For I = 0 To clients_commmode.GetUpperBound(0)
                .commmode_Combo.Items.Add(clients_commmode(I).trim)
            Next
            .commmode_Combo.SelectedIndex = 0

            For I = 0 To clients_commlvlr.GetUpperBound(0)
                .commlvlr_Combo.Items.Add(clients_commlvlr(I).trim)
            Next
            .commlvlr_Combo.SelectedIndex = 0

            For I = 0 To clients_commodr.GetUpperBound(0)
                .commodr_Combo.Items.Add(clients_commodr(I).trim)
            Next
            .commodr_Combo.SelectedIndex = 0

            For I = 0 To clients_mentfunc.GetUpperBound(0)
                .mentfunc_Combo.Items.Add(clients_mentfunc(I).trim)
            Next
            .mentfunc_Combo.SelectedIndex = 0

            For I = 0 To clients_adapfunc.GetUpperBound(0)
                .adapfunc_Combo.Items.Add(clients_adapfunc(I).trim)
            Next
            .adapfunc_Combo.SelectedIndex = 0

            For I = 0 To clients_mobility.GetUpperBound(0)
                .mobility_Combo.Items.Add(clients_mobility(I).trim)
            Next
            .mobility_Combo.SelectedIndex = 0

            For I = 0 To clients_mobassist.GetUpperBound(0)
                .mobassist_Combo.Items.Add(clients_mobassist(I).trim)
            Next
            .mobassist_Combo.SelectedIndex = 0

            For I = 0 To clients_armhand.GetUpperBound(0)
                .armhand_Combo.Items.Add(clients_armhand(I).trim)
            Next
            .armhand_Combo.SelectedIndex = 0

            For I = 0 To clients_vocaskills.GetUpperBound(0)
                .vocaskills_Combo.Items.Add(clients_vocaskills(I).trim)
            Next
            .vocaskills_Combo.SelectedIndex = 0

            For I = 0 To clients_educalvl.GetUpperBound(0)
                .educalvl_Combo.Items.Add(clients_educalvl(I).trim)
            Next
            .educalvl_Combo.SelectedIndex = 0

            For I = 0 To clients_social.GetUpperBound(0)
                .social_Combo.Items.Add(clients_social(I).trim)
            Next
            .social_Combo.SelectedIndex = 0

            For I = 0 To clients_transfer.GetUpperBound(0)
                .transfer_Combo.Items.Add(clients_transfer(I).trim)
            Next
            .transfer_Combo.SelectedIndex = 0

            For I = 0 To clients_toilet.GetUpperBound(0)
                .toilet_Combo.Items.Add(clients_toilet(I).trim)
            Next
            .toilet_Combo.SelectedIndex = 0

            For I = 0 To clients_eating.GetUpperBound(0)
                .eating_Combo.Items.Add(clients_eating(I).trim)
            Next
            .eating_Combo.SelectedIndex = 0

            For I = 0 To clients_meal.GetUpperBound(0)
                .meal_Combo.Items.Add(clients_meal(I).trim)
            Next
            .meal_Combo.SelectedIndex = 0

            For I = 0 To clients_bathing.GetUpperBound(0)
                .bathing_Combo.Items.Add(clients_bathing(I).trim)
            Next
            .bathing_Combo.SelectedIndex = 0

            For I = 0 To clients_dressing.GetUpperBound(0)
                .dressing_Combo.Items.Add(clients_dressing(I).trim)
            Next
            .dressing_Combo.SelectedIndex = 0

            For I = 0 To clients_grooming.GetUpperBound(0)
                .grooming_Combo.Items.Add(clients_grooming(I).trim)
            Next
            .grooming_Combo.SelectedIndex = 0

            For I = 0 To clients_intakstat.GetUpperBound(0)
                .intakstat_Combo.Items.Add(clients_intakstat(I).trim)
            Next
            .intakstat_Combo.SelectedIndex = 0

            For I = 0 To clients_reppayee.GetUpperBound(0)
                .rep_payee_Combo.Items.Add(clients_reppayee(I).trim)
            Next
            .rep_payee_Combo.SelectedIndex = 0

            For I = 0 To clients_provision.GetUpperBound(0)
                .provision_Combo.Items.Add(clients_provision(I).trim)
            Next
            .provision_Combo.SelectedIndex = 0

            For I = 0 To Axis1.GetUpperBound(0)
                .ComboBox1.Items.Add(Axis1(I, 0).trim)
            Next
            .ComboBox1.SelectedIndex = 0

            For I = 0 To Axis2.GetUpperBound(0)
                .ComboBox2.Items.Add(Axis2(I, 0).trim)
            Next
            .ComboBox2.SelectedIndex = 0

            For I = 0 To Axis3.GetUpperBound(0)
                .ComboBox3.Items.Add(Axis3(I, 0).trim)
            Next
            .ComboBox3.SelectedIndex = 0

            For I = 0 To Axis4.GetUpperBound(0)
                .ComboBox4.Items.Add(Axis4(I).trim)
            Next
            .ComboBox4.SelectedIndex = 0

            For I = 0 To medication.GetUpperBound(0)
                If Not medication(I) = Nothing Then '.Equals(System.DBNull.Value) Then
                    .medicine_Combo.Items.Add(medication(I))
                    .generic_Combo.Items.Add(medication(I))
                End If
            Next
            .medicine_Combo.SelectedIndex = 0
            .generic_Combo.SelectedIndex = 0

            oCmd.CommandText = "SELECT LOCATION, LONGTITLE, HTB, FIELDD, ITEM, PIKNAME_KEY, PIKLIST_KEY FROM PIKLIST WHERE FIELDD = 'MEDS.DOSAGE' ORDER BY ORDR, ITEM"
            daPkList.SelectCommand = oCmd
            Try
                daPkList.Fill(dsPkList, "MedsDosage")
            Catch ex As Exception
                MsgBox("Error: Unable to select from PIKLIST table for MEDS.DOSAGE " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PIKLIST")
            End Try
            If dsPkList.Tables("MedsDosage").Rows.Count > 0 Then
                Dim RowPkList As DataRow
                For Each RowPkList In dsPkList.Tables("MedsDosage").Rows
                    .dosage_Combo.Items.Add(RowPkList("item").trim)
                Next
                .dosage_Combo.SelectedIndex = 0
            End If

            oCmd.CommandText = "SELECT LOCATION, LONGTITLE, HTB, FIELDD, ITEM, PIKNAME_KEY, PIKLIST_KEY FROM PIKLIST WHERE FIELDD = 'MEDS.ROUTE' ORDER BY ORDR, ITEM"
            daPkList.SelectCommand = oCmd
            Try
                daPkList.Fill(dsPkList, "MedsRoute")
            Catch ex As Exception
                MsgBox("Error: Unable to select from PIKLIST table for MEDS.ROUTE " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PIKLIST")
            End Try
            If dsPkList.Tables("MedsRoute").Rows.Count > 0 Then
                Dim RowPkList As DataRow
                For Each RowPkList In dsPkList.Tables("MedsRoute").Rows
                    .route_Combo.Items.Add(RowPkList("item").trim)
                Next
                .route_Combo.SelectedIndex = 0
            End If

            oCmd.CommandText = "SELECT LOCATION, LONGTITLE, HTB, FIELDD, ITEM, PIKNAME_KEY, PIKLIST_KEY FROM PIKLIST WHERE FIELDD = 'MEDS.FREQ' ORDER BY ORDR, ITEM"
            daPkList.SelectCommand = oCmd
            Try
                daPkList.Fill(dsPkList, "MedsFreq")
            Catch ex As Exception
                MsgBox("Error: Unable to select from PIKLIST table for MEDS.FREQ " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PIKLIST")
            End Try
            If dsPkList.Tables("MedsFreq").Rows.Count > 0 Then
                Dim RowPkList As DataRow
                For Each RowPkList In dsPkList.Tables("Medsfreq").Rows
                    .med_freq_Combo.Items.Add(RowPkList("item").trim)
                Next
                .med_freq_Combo.SelectedIndex = 0
            End If

            'ASSISDEV.DOMAIN
            oCmd.CommandText = "SELECT LOCATION, LONGTITLE, HTB, FIELDD, ITEM, PIKNAME_KEY, PIKLIST_KEY FROM PIKLIST WHERE FIELDD = 'ASSISDEV.DOMAIN' ORDER BY ORDR, ITEM"
            daPkList.SelectCommand = oCmd
            Try
                daPkList.Fill(dsPkList, "domain")
            Catch ex As Exception
                MsgBox("Error: Unable to select from PIKLIST table for ASSISDEV.DOMAIN " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PIKLIST")
            End Try
            If dsPkList.Tables("domain").Rows.Count > 0 Then
                Dim RowPkList As DataRow
                For Each RowPkList In dsPkList.Tables("domain").Rows
                    .domain_Combo.Items.Add(RowPkList("item").trim)
                Next
                .domain_Combo.SelectedIndex = 0
            End If

            .Combo3.Items.Add("Proposed")
            .Combo3.Items.Add("Approved")
            .Combo3.Items.Add("Approved (start later)")
            .Combo3.Items.Add("Disapproved")
            .Combo3.Items.Add("Completed")
            .Combo3.Items.Add("Discontinued")
            .Combo3.SelectedIndex = 0

            .do_Combo.Items.Add("Day")
            .do_Combo.Items.Add("Week")
            .do_Combo.Items.Add("Month")
            .do_Combo.Items.Add("Year")

            .record_Combo.Items.Add("Day")
            .record_Combo.Items.Add("Week")
            .record_Combo.Items.Add("Month")
            .record_Combo.Items.Add("Year")

            '"select objno,obj_key from objectiv where client_key="+trim(str(openclikey))+" and is_current = 1 order by objno"
            oCmd.CommandText = "select objno,obj_key from objectiv where client_key=" + openclikey.ToString.Trim + " and is_current = 1 order by objno"
            daPkList.SelectCommand = oCmd
            Try
                daPkList.Fill(dsPkList, "objno")
            Catch ex As Exception
                MsgBox("Error: Unable to select from table objectiv " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select objectives")
            End Try
            If dsPkList.Tables("objno").Rows.Count > 0 Then
                ReDim ObjNoRay(dsPkList.Tables("objno").Rows.Count - 1)
                Dim z As Integer = 0
                Dim RowPkList As DataRow
                For Each RowPkList In dsPkList.Tables("objno").Rows
                    ObjNoRay(z).ObjNo = RowPkList("objno").trim
                    ObjNoRay(z).ObjKey = RowPkList("obj_key")
                    z = z + 1
                Next
            End If

            oCmd.CommandText = "select location, longtitle, htb, fieldd, item from piklist where fieldd='SCHEDULE.LOCATION' order by ordr, item"
            daPkList.SelectCommand = oCmd
            Try
                daPkList.Fill(dsPkList, "schedloc")
            Catch ex As Exception
                MsgBox("Error: Unable to select from PIKLIST table for SCHEDULE.LOCATION " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PIKLIST")
            End Try
            If dsPkList.Tables("schedloc").Rows.Count > 0 Then
                Dim RowPkList As DataRow
                For Each RowPkList In dsPkList.Tables("schedloc").Rows
                    .location_Combo.Items.Add(RowPkList("item").trim)
                Next
                .location_Combo.SelectedIndex = 0
            End If
        End With 'oCliScres

        dsPkList.Clear()
        dsPkList.Dispose()
        dsPkList = Nothing
        daPkList.Dispose()
        daPkList = Nothing

    End Sub

    'Private Sub DataGrid1_CurrentCellChanged(ByVal sender As System.Object, ByVal ne As System.EventArgs)
    '    FreshenTextBoxes()
    'End Sub

    'Private Sub title_Text_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    If DataGrid2.CurrentRowIndex >= 0 Then
    '        dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(0) = title_Text.Text
    '    End If
    'End Sub
    'Private Sub provider_Combo_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    If DataGrid2.CurrentRowIndex >= 0 Then
    '        dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(1) = provider_Combo.Text
    '    End If
    'End Sub
    'Private Sub supp_start_Text_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    If DataGrid2.CurrentRowIndex >= 0 Then
    '        dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(2) = supp_start_Text.Text
    '    End If
    'End Sub
    'Private Sub supp_endd_Text_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    If DataGrid2.CurrentRowIndex >= 0 Then
    '        dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(3) = supp_endd_Text.Text
    '    End If
    'End Sub
    'Private Sub ru_Combo_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    If DataGrid2.CurrentRowIndex >= 0 Then
    '        dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(4) = ru_Combo.Text
    '    End If
    'End Sub
    'Private Sub progloc_Combo_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    If DataGrid2.CurrentRowIndex >= 0 Then
    '        dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(5) = progloc_Combo.Text
    '    End If
    'End Sub
    'Private Sub reascomp_Text_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    If DataGrid2.CurrentRowIndex >= 0 Then
    '        dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(6) = reascomp_Text.Text
    '    End If
    'End Sub
    'Private Sub status_Combo_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    If DataGrid2.CurrentRowIndex >= 0 Then
    '        dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(7) = status_Combo.Text
    '    End If
    'End Sub
    'Private Sub progtype_Combo_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    If DataGrid2.CurrentRowIndex >= 0 Then
    '        dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(8) = progtype_Combo.Text
    '    End If
    'End Sub
    'Private Sub code1_contact_Text_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    If DataGrid2.CurrentRowIndex >= 0 Then
    '        dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(9) = code1_contact_Text.Text
    '    End If
    'End Sub
    'Private Sub code2_phone_Text_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    If DataGrid2.CurrentRowIndex >= 0 Then
    '        dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(10) = code2_phone_Text.Text
    '    End If
    'End Sub
    'Private Sub code3_othrinfo_Text_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    If DataGrid2.CurrentRowIndex >= 0 Then
    '        dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(11) = code3_othrinfo_Text.Text
    '    End If
    'End Sub
    'Private Sub supp_notes_Edit_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    If DataGrid2.CurrentRowIndex >= 0 Then
    '        dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(12) = supp_notes_Edit.Text
    '    End If
    'End Sub
    'Private Sub TextBox4_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
    '    If DataGrid2.CurrentRowIndex >= 0 Then
    '        dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(14) = TextBox4.Text
    '    End If
    'End Sub
    Private Sub SetInitialValues()
        ' Set initial display values for Key Information

        With oCliScres
            .address1_Text.Text = ""
            .address2_Text.Text = ""
            .admiss_Text.Text = ""
            .aka_Text.Text = ""
            .city_Text.Text = ""
            .cli_dob_Text.Text = ""
            .cliname_Text1.Text = ""
            .cliname_Text2.Text = ""
            .cliname_Text3.Text = ""
            .clino_Text.Text = ""
            .contact_Text.Text = ""
            .hphone_Text.Text = ""
            .excaseman_Text.Text = ""
            .dayprog_Text.Text = ""
            .medicaid_Text.Text = ""
            .medicare_Text.Text = ""
            .maid_Text.Text = ""
            .marital_Combo.Text = ""
            .PictureFileName.Text = ""
            .sex_Combo.Text = ""
            .ssn_Text.Text = ""
            .state_Combo.Text = ""
            .Text15.Text = ""
            .Text23.Text = ""
            .Text24.Text = ""
            .Text25.Text = ""
            .Text26.Text = ""
            .Text4.Text = ""
            .Text5.Text = ""
            .wphone_Text.Text = ""
            .zip_Text.Text = ""
            .race_Combo.Text = ""
            .countyleg_Combo.Text = ""
            .countybirth_Combo.Text = ""
            .caseman_Combo.Text = ""
            .locat_Combo.Text = ""
            .lastpdp_Text.Text = ""
            .nextpdp_Text.Text = ""
            'set initial display values for Contacts
            .relation_Pickfly.Text = ""
            .fam_contacts_address_Text.Text = ""
            .fam_contacts_address2_Text.Text = ""
            .fam_contacts_city_Text.Text = ""
            .fam_contacts_dob_Text.Text = ""
            .fam_contacts_hphone_Text.Text = ""
            .fam_contacts_notes_Edit.Text = ""
            .fam_contacts_pager_Text.Text = ""
            .fam_contacts_ssn_Text.Text = ""
            .fam_contacts_state_Combo.Text = ""
            .fam_contacts_wphone_Text.Text = ""
            .fam_contacts_zip_Text.Text = ""

            timearray(0) = Now
            Dim daCliInfo As New OdbcDataAdapter
            Dim dsCliInfo As New DataSet
            Dim ratio As Double
            .Visible = False
            '.origHeight = oCliScres.Height '.ClientSize.Height
            '.origWidth = oCliScres.Width '.ClientSize.Width
            .Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            .Width = PPSMainForm.ClientRectangle.Width
            .Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            .Left = 0
            'oCliScres = DirectCast(Me, CliScres)
            StafForm = oCliScres
            ContactsForm = oCliScres
            CliForm = oCliScres
            oCliScres.Visible = False

            'ResizeMe2(oCliScres)

            'SendMessageA(PPSMainForm.Handle, New IntPtr(WM_SETREDRAW), New IntPtr(1), IntPtr.Zero)

            'Public cliscresform, stafform, contactsform, cliform
            'if vartype(dacliwind)="O"
            '  dacliwind.visible=false
            '  dacliwind.windowstate=1
            'endif
            'if innewcli
            '  key2use=-6754
            'else
            '  key2use=openclikey
            'endif
            'CliScresForm.clientkey=key2use


        End With 'oCliScres

    End Sub
    Friend Sub ActionOnContacts_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

    End Sub 'ActionOnContacts_Click

    'Private Sub CallCurrentCellChanged()
    '    AddHandler DataGrid1.CurrentCellChanged, AddressOf DataGrid1_CurrentCellChanged
    '    Freshen_Contacts_textboxes(ds_Contacts)
    'End Sub 'CallCurrentCellChanged

    Private Sub Freshen_Contacts_textboxes(ByVal ds_Contacts As DataSet)

        With oCliScres
            Try
                If .GSel1.DataGrid.CurrentRowIndex < ds_Contacts.Tables(0).Rows.Count Then
                    .fam_contacts_address_Text.Text = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(1)
                    .fam_contacts_address2_Text.Text = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(2)
                    .fam_contacts_city_Text.Text = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3)
                    .fam_contacts_state_Combo.Text = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(4)
                    .fam_contacts_zip_Text.Text = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(5)
                    .fam_contacts_ssn_Text.Text = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(6)
                    .guardian_Check.Checked = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(7)
                    .emergency_Check.Checked = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(8)
                    .fam_contacts_hphone_Text.Text = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(9)
                    .fam_contacts_wphone_Text.Text = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(10)
                    .relation_Pickfly.Text = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(11)
                    .fam_contacts_dob_Text.Text = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(12)
                    .fam_contacts_notes_Edit.Text = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(13)
                    .nextofkin_Check.Checked = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(14)
                    .fam_contacts_pager_Text.Text = ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(15)
                Else
                    .fam_contacts_address_Text.Text = ""
                    .fam_contacts_address2_Text.Text = ""
                    .fam_contacts_city_Text.Text = ""
                    .fam_contacts_state_Combo.Text = ""
                    .fam_contacts_zip_Text.Text = ""
                    .fam_contacts_ssn_Text.Text = ""
                    .guardian_Check.Checked = False
                    .emergency_Check.Checked = False
                    .fam_contacts_hphone_Text.Text = ""
                    .fam_contacts_wphone_Text.Text = ""
                    .relation_Pickfly.Text = ""
                    .fam_contacts_dob_Text.Text = ""
                    .fam_contacts_notes_Edit.Text = ""
                    .nextofkin_Check.Checked = False
                    .fam_contacts_pager_Text.Text = ""
                End If
            Catch ex As Exception
                .fam_contacts_address_Text.Text = ""
                .fam_contacts_address2_Text.Text = ""
                .fam_contacts_city_Text.Text = ""
                .fam_contacts_state_Combo.Text = ""
                .fam_contacts_zip_Text.Text = ""
                .fam_contacts_ssn_Text.Text = ""
                .guardian_Check.Checked = False
                .emergency_Check.Checked = False
                .fam_contacts_hphone_Text.Text = ""
                .fam_contacts_wphone_Text.Text = ""
                .relation_Pickfly.Text = ""
                .fam_contacts_dob_Text.Text = ""
                .fam_contacts_notes_Edit.Text = ""
                .nextofkin_Check.Checked = False
                .fam_contacts_pager_Text.Text = ""
            End Try
        End With 'oCliScres

    End Sub
    Private Sub Freshen_DSM_textboxes(ByVal dsDSM4Diag As DataSet)
        '0. datename(month,as_date)+' '+datename(day,as_date)+', '+datename(year,as_date) as as_date, 
        '1. dsm4axis1, 
        '2. dsm4axis2, 
        '3. dsm4axis3, 
        '4. dsm4axis4, 
        '5. dsm4axis5, 
        '6. dsm4sofa, 
        '7. dsm4_key()

        With oCliScres
            Try
                If .GSel3.DataGrid.CurrentRowIndex < dsDSM4Diag.Tables(0).Rows.Count Then
                    .HTextBox1.Text = dsDSM4Diag.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex)(1)
                    .HTextBox2.Text = dsDSM4Diag.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex)(2)
                    .HTextBox3.Text = dsDSM4Diag.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex)(3)
                    .HTextBox4.Text = dsDSM4Diag.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex)(4)
                    .Spinner1.Text = dsDSM4Diag.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex)(5)
                    .Spinner2.Text = dsDSM4Diag.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex)(6)
                Else
                    .HTextBox1.Text = ""
                    .HTextBox2.Text = ""
                    .HTextBox3.Text = ""
                    .HTextBox4.Text = ""
                    .Spinner1.Text = 0
                    .Spinner2.Text = 0
                End If
            Catch ex As Exception
                .HTextBox1.Text = ""
                .HTextBox2.Text = ""
                .HTextBox3.Text = ""
                .HTextBox4.Text = ""
                .Spinner1.Text = 0
                .Spinner2.Text = 0
            End Try
        End With 'oCliScres

    End Sub
    Private Sub Freshen_Supports_textboxes(ByVal dsSupports As DataSet)

        With oCliScres
            Try
                If .GSel2.DataGrid.CurrentRowIndex < dsSupports.Tables(0).Rows.Count Then
                    If .GSel2.DataGrid.CurrentRowIndex >= 0 Then
                        .title_Text.Text = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(0)
                        .provider_Combo.Text = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(1)
                        .supp_start.Value = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(2)
                        .supp_endd.Value = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(3)
                        .ru_Combo.Text = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(4)
                        .progloc_Combo.Text = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(5)
                        .reascomp_Text.Text = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(6)
                        .status_Combo.Text = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(7)
                        .progtype_Combo.Text = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(8)
                        .code1_contact_Text.Text = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(9)
                        .code2_phone_Text.Text = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(10)
                        .code3_othrinfo_Text.Text = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(11)
                        .supp_notes_Edit.Text = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(12)
                        .subtitle_Text.Text = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(16)
                        Dim I As Integer
                        For I = 0 To allStaff.GetUpperBound(0)
                            If allStaff(I).StaffKey = dsSupports.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(13) Then
                                .supp_resp_Combo.SelectedIndex = I
                                Exit For
                            End If
                        Next
                        'TextBox4.Text = dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(13)
                        'TextBox4.Text = dsSupports.Tables(0).Rows(DataGrid2.CurrentRowIndex)(14)
                    End If
                Else
                    .title_Text.Text = ""
                    .subtitle_Text.Text = ""
                    .provider_Combo.Text = ""
                    .supp_start.Value = #1/1/1900#
                    .supp_endd.Value = #1/1/1900#
                    .ru_Combo.Text = ""
                    .progloc_Combo.Text = ""
                    .reascomp_Text.Text = ""
                    .status_Combo.Text = ""
                    .progtype_Combo.Text = ""
                    .code1_contact_Text.Text = ""
                    .code2_phone_Text.Text = ""
                    .code3_othrinfo_Text.Text = ""
                    .supp_notes_Edit.Text = ""
                    Dim I As Integer
                    For I = 0 To allStaff.GetUpperBound(0)
                        If allStaff(I).StaffKey = dsSupports.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(13) Then
                            .supp_resp_Combo.SelectedIndex = I
                            Exit For
                        End If
                    Next
                End If
            Catch ex As Exception
                .title_Text.Text = ""
                .subtitle_Text.Text = ""
                .provider_Combo.Text = ""
                .supp_start.Value = #1/1/1900#
                .supp_endd.Value = #1/1/1900#
                .ru_Combo.Text = ""
                .progloc_Combo.Text = ""
                .reascomp_Text.Text = ""
                .status_Combo.Text = ""
                .progtype_Combo.Text = ""
                .code1_contact_Text.Text = ""
                .code2_phone_Text.Text = ""
                .code3_othrinfo_Text.Text = ""
                .supp_notes_Edit.Text = ""
            End Try
        End With 'oCliScres

    End Sub
    Friend Sub ActionOnForm1_Layout(ByVal sender As Object, ByVal e As System.Windows.Forms.LayoutEventArgs)
        '
        'FoxPro Cliscres form init code follow:
        '
        '        lparameters(tabno)
        '        oCliScres.holdhelp = helpvect
        '        oCliScres.bailclikey = openclikey
        '        helpvect = "KEYINFO"
        '        cap = mkplural(refertocli)
        '        capt = " Served"
        '        If tabno = 0 Then
        '            openclikey = 0
        '            tabno = 1
        '            For y = 1 To alen(oCliScres.dataray, 2)
        '    fty=CliScresForm.fieltype[y]
        '    do case
        '    case fty="L"
        '      this.dataray[1,y]=false
        '    case fty="D" .or. fty="T"
        '      this.dataray[1,y]='  /  /    '
        '    case fty="N"
        '      this.dataray[1,y]=0
        '                    otherwise()
        '      this.dataray[1,y]=""
        '                    endcase()
        '  next
        '  dodefault(true)
        '            If this.informinsert Then
        '    CliScresForm.dataray[1,196]=getakey("clients")
        '    CliScresForm.forminsertedkey=CliScresForm.dataray[1,196]
        '                With CliScresForm.pageframe1
        '      .page6.gsel1.foreignkeyvalue[1]=CliScresForm.forminsertedkey
        '      .page9.gsel2.foreignkeyvalue[1]=CliScresForm.forminsertedkey
        '      .page10.gsel3.foreignkeyvalue[1]=CliScresForm.forminsertedkey
        '      .page11.gsel4.foreignkeyvalue[1]=CliScresForm.forminsertedkey
        '      .page12.gsel5.foreignkeyvalue[1]=CliScresForm.forminsertedkey
        '      .page13.gsel7.foreignkeyvalue[1]=CliScresForm.forminsertedkey
        '      .page14.gsel6.foreignkeyvalue[1]=CliScresForm.forminsertedkey
        '                    endwith()
        '  endif
        '            CliScresForm.pageframe1.page1.cliname_Text1.setfocus()
        '        Else
        '  dodefault(false)
        '            this.pageframe1.pages([tabno].setfocus)
        '  do case
        '  case tabno=1
        '                helpvect = "KEYINFO"
        '  case tabno=2
        '                helpvect = "INCOME"
        '  case tabno=3
        '                helpvect = "SKILLS"
        '  case tabno=4
        '                helpvect = "DSM4"
        '  case tabno=5
        '                helpvect = "ACCOUNTS"
        '  case tabno=6
        '                helpvect = "HEALTH"
        '  case tabno=7
        '                helpvect = "TEAMMEMB"
        '  case tabno=8
        '                helpvect = "CONTACTS"
        '  case tabno=9
        '                helpvect = "BEHAVIOR"
        '  case tabno=10
        '                helpvect = "ENROLL"
        '  case tabno=11
        '                helpvect = "SOCIAL"
        '  case tabno=12
        '                helpvect = "MEDS"
        '  case tabno=13
        '                helpvect = "SCHEDULE"
        '  case tabno=14
        '                helpvect = "ASSISDEV"
        '                endcase()
        'endif
        '        For z = 1 To 14
        '  CliScresForm.pageframe1.pages[z].fontsize=max(7,CliScresForm.pageframe1.pages[z].fontsize)
        '        Next
        'first=trim(CliScresForm.dataray[1,4])
        'middlen=trim(CliScresForm.dataray[1,5])
        'lastn=trim(CliScresForm.dataray[1,6])
        'CliScresForm.text=refertoclis+capt+' - '+first+' '+middlen+' '+lastn
        '        hpf = CliScresForm.pageframe1.height
        '        CliScresForm.pageframe1.height = CliScresForm.pageframe1.height - 1
        '        CliScresForm.pageframe1.height = hpf
        'this.admitted=CliScresForm.dataray[1,3]
        '        CliScresForm.lastexam = ctod("  /  /  ")
        'if permitted("DSM4","SELECT") and permitted("DSM4DIAG","SELECT") and permitted("ICD9","SELECT")
        '  CliScresForm.lastexam=ltod(this.pageframe1.page6.gsel1.dataray[max(1,this.pageframe1.page6.gsel1.list.listindex),1])
        '  if "  /  /  "==dtoc(CliScresForm.lastexam)
        '                this.pageframe1.page6.gsel1.textbox1.validexp = "'  /  /  '=this.value .or. ((ctod(this.value)>=ctod(CliScresForm.admitted)) and (ctod(this.value)<=date()))"
        '            Else
        '                this.pageframe1.page6.gsel1.textbox1.validexp = "'  /  /  '=this.value .or. ((ctod(this.value)>=ctod(oCliScres.admitted)) and (ctod(this.value)>=oCliScres.lastexam) and (ctod(this.value)<=date()))"
        '            End If
        '            this.pageframe1.page6.gsel1.textbox1.validmessage = "Date should be after " + oCliScres.admitted + " (Admitted date from Key Information) or after last exam date whichever is more recent and not in the future."
        '        End If
        'if oCliScres.dataray[1,26]>0 and ascan(allstaff,oCliScres.dataray[1,26])>0
        '  this.pageframe1.page1.caseman_combo.listindex=asubscript(allstaff,ascan(allstaff,oCliScres.dataray[1,26]),1)
        '        Else
        '            this.pageframe1.page1.caseman_combo.listindex = 0
        '        End If
        '        allstaffrow = 0
        'allstaffelem=ascan(allstaff,oCliScres.pageframe1.page13.gsel7.dataray[max(1,oCliScres.pageframe1.page13.gsel7.list.listindex),27])
        '        If allstaffelem > 0 Then
        '            allstaffrow = asubscript(allstaff, allstaffelem, 1)
        '        End If
        '        oCliScres.pageframe1.page13.resp_combo.listindex = allstaffrow
        '        If oCliScres.informinsert Then
        '            With oCliScres.pageframe1
        '    .page2.enabled=false
        '    .page3.enabled=false
        '    .page4.enabled=false
        '    .page5.enabled=false
        '    .page6.enabled=false
        '    .page7.enabled=false
        '    .page8.enabled=false
        '    .page9.enabled=false
        '    .page10.enabled=false
        '    .page11.enabled=false
        '    .page12.enabled=false
        '    .page13.enabled=false
        '    .page14.enabled=false
        '                endwith()
        'endif
        '        oCliScres.disableedits()
        '        this.windowstate = 2
        '        oCliScres.pageframe1.page10.relation_Pickfly.doinit()
        'oCliScres.pageframe1.page10.nextofkin_Check.Visible=false


    End Sub 'ActionOnForm1_Layout
    Public Sub disableedits()
        Dim z As Integer
        If Not (permitted("CLIENTS", "UPDATE")) Then
            For z = 0 To oCliScres.Controls.Count - 1
                If oCliScres.GetType.Name <> "Label" Then
                    'oCliScres.controls.Enabled(z) = False
                End If
            Next
        End If
        'If Not (permitted("CLIENTS", "UPDATE")) Then
        '    For Each Control In CliScresForm.pageframe1.page1.controls
        '        If Control.baseclass <> "Label" Then
        '            Control.Enabled = False
        '        End If
        '    Next
        'End If
        'If Not (permitted("CLIENTS", "UPDATE")) Then
        '    For Each Control In CliScresForm.pageframe1.page2.controls
        '        If Control.baseclass <> "Label" Then
        '            Control.Enabled = False
        '        End If
        '    Next
        'End If
        'If Not (permitted("CLIENTS", "UPDATE")) Then
        '    For Each Control In CliScresForm.pageframe1.page3.controls
        '        If Control.baseclass <> "Label" Then
        '            Control.Enabled = False
        '        End If
        '    Next
        'End If
        'If Not (permitted("CLIENTS", "UPDATE")) Then
        '    For Each Control In CliScresForm.pageframe1.page4.controls
        '        If Control.baseclass <> "Label" Then
        '            Control.Enabled = False
        '        End If
        '    Next
        'End If
        'If Not (permitted("CLIENTS", "UPDATE")) Then
        '    For Each Control In CliScresForm.pageframe1.page5.controls
        '        If Control.baseclass <> "Label" Then
        '            Control.Enabled = False
        '        End If
        '    Next
        'End If
        'If Not (permitted("CLIENTS", "UPDATE")) Then
        '    For Each Control In CliScresForm.pageframe1.page7.controls
        '        If Control.baseclass <> "Label" Then
        '            Control.Enabled = False
        '        End If
        '    Next
        'End If
        'If Not (permitted("CLIENTS", "UPDATE")) Then
        '    For Each Control In CliScresForm.pageframe1.page8.controls
        '        If Control.baseclass <> "Label" Then
        '            Control.Enabled = False
        '        End If
        '    Next
        'End If
        'If Not mviewpage1 Then
        '    CliScresForm.pageframe1.page1.enabled = False
        'End If
        'If Not mviewpage2 Then
        '    CliScresForm.pageframe1.page2.enabled = False
        'End If
        'If Not mviewpage3 Then
        '    CliScresForm.pageframe1.page3.enabled = False
        'End If
        'If Not mviewpage4 Then
        '    CliScresForm.pageframe1.page4.enabled = False
        'End If
        'If Not mviewpage5 Then
        '    CliScresForm.pageframe1.page5.enabled = False
        'End If
        'If Not mviewpage7 Then
        '    CliScresForm.pageframe1.page7.enabled = False
        'End If
        'If Not mviewpage8 Then
        '    CliScresForm.pageframe1.page8.enabled = False
        'End If
        oCliScres.Visible = True

    End Sub
    Public Sub TweekGrants()
        'local(qg, rejustify, nukey, closecon, z, it, it2, formref, client_key, occ)
        '*if CliScresForm.deferredupdatecount>0
        'formref = CliScresForm
        'client_key=CliScresForm.dataray[1,196]
        'closecon=false
        'If VarType(oConnection) <> "O" Then
        '    closecon=true
        '    do getconn
        '    *!*	    public oConnection
        '    *!*	    oConnection = CreateObject("adodb.connection")
        '    *!*	    oConnection.ConnectionString="PROVIDER=SQLOLEDB;SERVER="+trim(odbcservername)+";DATABASE="+trim(odbcdatabase)+";UID="+trim(odbcusername)+";PWD="+trim(loginpass)+";"
        '    *!*	    oConnection.Open
        'endif
        'oWasGranted = oConnection.Execute("SELECT GRANTS.GRANT_KEY, GRANTS.STAFF_KEY FROM GRANTS WHERE AUTODELETE=1 AND CLIENT_KEY=" + LTrim(Str(client_key)))
        'Do While (.not.oWasGranted.eof)
        '    oldres = oWasGranted.Fields("STAFF_KEY").value
        '    oWGChecks = oConnection.Execute("SELECT ALLRIGHTS,SECUCASMAN,SECUOBJECT,SECUSERVOB,SECUASSIGN,SECUSCHEDU,SECUCASEIS,SECUCASEKEY,SECULOCATI,SECULOCAT2,SECUDAYPRO,SECUDAYPR2,SECUSPECIF,SECUSPECI2 FROM STAFF WHERE STAFF_KEY=" + LTrim(Str(oldres)))
        '    cansee=oWGChecks.fields("SECUCASMAN").value and formref.dataray[1,26]=oldres
        '    cansee=cansee.or.oWGChecks.fields("SECUCASEIS").value and formref.dataray[1,26]=oWGChecks.fields("SECUCASEKEY").value
        '    cansee=cansee.or.oWGChecks.fields("SECULOCATI").value and formref.dataray[1,28]=oWGChecks.fields("SECULOCAT2").value
        '    cansee=cansee.or.oWGChecks.fields("SECUDAYPRO").value and formref.dataray[1,28]=oWGChecks.fields("SECUDAYPR2").value
        '    if (.not. cansee) and oWGChecks.Fields("SECUOBJECT").value
        '        oHasATrain = oConnection.Execute("SELECT OBJ_KEY FROM OBJECTIV WHERE RESP_KEY=" + LTrim(Str(oldres)) + " AND CLIENT_KEY=" + LTrim(Str(client_key)))
        '        cansee=cansee .or. .not. oHasATrain.eof
        '        oHasATrain.Close()
        '        oHasATrain = ""
        '        release(oHasATrain)
        '    End If
        '    if (.not. cansee) and oWGChecks.Fields("SECUSERVOB").value
        '        oHasAServ = oConnection.Execute("SELECT SERVOBJ_KEY FROM SERVOBJ WHERE PLAN_KEY=0 AND RESP_KEY=" + LTrim(Str(oldres)) + " AND CLIENT_KEY=" + LTrim(Str(client_key)))
        '        cansee=cansee .or. .not. oHasAServ.eof
        '        oHasAServ.Close()
        '        oHasAServ = ""
        '        release(oHasAServ)
        '    End If
        '    if (.not. cansee) and oWGChecks.Fields("SECUASSIGN").value
        '        oHasAssign = oConnection.Execute("SELECT SERVOBJ_KEY FROM SERVOBJ WHERE PLAN_KEY!=0 AND RESP_KEY=" + LTrim(Str(oldres)) + " AND CLIENT_KEY=" + LTrim(Str(client_key)))
        '        cansee=cansee .or. .not. oHasAssign.eof
        '        oHasAssign.Close()
        '        oHasAssign = ""
        '        release(oHasAssign)
        '    End If
        '    if (.not. cansee) and oWGChecks.Fields("SECUSCHEDU").value
        '        oHasSched = oConnection.Execute("SELECT SCHED_KEY FROM SCHEDULE WHERE RESP_KEY=" + LTrim(Str(oldres)) + " AND CLIENT_KEY=" + LTrim(Str(client_key)))
        '        cansee=cansee .or. .not. oHasSched.eof
        '        oHasSched.Close()
        '        oHasSched = ""
        '        release(oHasSched)
        '    End If
        '    if (.not. cansee) and oWGChecks.Fields("SECUCASEIS").value
        '        oHasMyQ = oConnection.Execute("SELECT CLIENT_KEY FROM CLIENTS WHERE RESP_KEY=" + LTrim(Str(oWGChecks.Fields("SECUCASEKEY").value)) + " AND CLIENT_KEY=" + LTrim(Str(client_key)))
        '        cansee=cansee .or. .not. oHasMyQ.eof
        '        oHasMyQ.Close()
        '        oHasMyQ = ""
        '        release(oHasMyQ)
        '    End If
        '    if (.not. cansee) and oWGChecks.Fields("SECULOCATI").value
        '        oLivesHere = oConnection.Execute("SELECT CLIENT_KEY FROM CLIENTS WHERE LOCATION='" + oWGChecks.Fields("SECULOCAT2").value + "' AND CLIENT_KEY=" + LTrim(Str(client_key)))
        '        cansee=cansee .or. .not. oLivesHere.eof
        '        oLivesHere.Close()
        '        oLivesHere = ""
        '        release(oLivesHere)
        '    End If
        '    if (.not. cansee) and oWGChecks.Fields("SECUDAYPRO").value
        '        oDayProgram = oConnection.Execute("SELECT CLIENT_KEY FROM CLIENTS WHERE DAYPROGRAM='" + oWGChecks.Fields("SECUDAYPR2").value + "' AND CLIENT_KEY=" + LTrim(Str(client_key)))
        '        cansee=cansee .or. .not. oDayProgram.eof
        '        oDayProgram.Close()
        '        oDayProgram = ""
        '        release(oDayProgram)
        '    End If
        '    if (.not. cansee) and oWGChecks.Fields("SECUSPECIF").value
        '        oCliCond = oConnection.Execute("SELECT CLIENT_KEY FROM CLIENTS WHERE " + oWGChecks.Fields("SECUSPECI2").value + " AND CLIENT_KEY=" + LTrim(Str(client_key)))
        '        cansee=cansee .or. .not. oCliCond.eof
        '        oCliCond.Close()
        '        oCliCond = ""
        '        release(oCliCond)
        '    End If
        '    if (.not. cansee) and permitted("GRANTS","DELETE")
        '        oConnection.Execute("DELETE GRANTS WHERE AUTODELETE=1 AND STAFF_KEY=" + LTrim(Str(oldres)) + " AND CLIENT_KEY=" + LTrim(Str(client_key)))
        '    End If
        '    oWGChecks.Close()
        '    oWGChecks = ""
        '    release(oWGChecks)
        '    oWasGranted.MoveNext()
        'Loop
        'oWasGranted.Close()
        'oWasGranted = ""
        'release(oWasGranted)
        'occ = "SELECT STAFF_KEY,ALLRIGHTS,SECUCASMAN,SECUCASEIS,SECUCASEKEY,SECULOCATI,SECULOCAT2,SECUDAYPRO,SECUDAYPR2,SECUSPECIF,SECUSPECI2 FROM STAFF WHERE SECUCASMAN=1 OR SECUCASEIS=1 OR SECULOCATI=1 OR SECUDAYPRO=1 OR SECUSPECIF=1"
        'oCredChecks = oConnection.Execute(occ)
        'Do While (.not.oCredChecks.eof)
        '    newres = oCredChecks.fields("STAFF_KEY").value
        '    oIsNewGranted = oConnection.Execute("SELECT GRANTS.GRANT_KEY FROM GRANTS WHERE STAFF_KEY=" + LTrim(Str(newres)) + " AND CLIENT_KEY=" + LTrim(Str(client_key)))
        '    If oIsNewGranted.eof Then
        '            cansee=oCredChecks.fields("SECUCASMAN").value and formref.dataray[1,26]=newres
        '            cansee=cansee.or.oCredChecks.fields("SECUCASEIS").value and formref.dataray[1,26]=oCredChecks.fields("SECUCASEKEY").value
        '            cansee=cansee.or.oCredChecks.fields("SECULOCATI").value and formref.dataray[1,28]=oCredChecks.fields("SECULOCAT2").value
        '            cansee=cansee.or.oCredChecks.fields("SECUDAYPRO").value and formref.dataray[1,28]=oCredChecks.fields("SECUDAYPR2").value
        '            if (.not. cansee) and oCredChecks.Fields("SECUSPECIF").value
        '            oCliCond = oConnection.Execute("SELECT CLIENT_KEY FROM CLIENTS WHERE " + oCredChecks.Fields("SECUSPECI2").value + " AND CLIENT_KEY=" + LTrim(Str(client_key)))
        '                cansee=cansee .or. .not. oCliCond.eof
        '            oCliCond.Close()
        '            oCliCond = ""
        '            release(oCliCond)
        '        End If
        '            if cansee and permitted("GRANTS","INSERT")
        '            ngk = getakey("GRANTS")
        '            oConnection.Execute("INSERT GRANTS (AUTODELETE, GRANTTYPE, STAFF_KEY, CLIENT_KEY, GRANT_KEY) VALUES (1, 'P', " + LTrim(Str(newres)) + ", " + LTrim(Str(client_key)) + ", " + LTrim(Str(ngk)) + ")")
        '        End If
        '    End If
        '    oIsNewGranted.Close()
        '    oIsNewGranted = ""
        '    release(oIsNewGranted)
        '    oCredChecks.MoveNext()
        'Loop
        'oCredChecks.Close()
        'oCredChecks = ""
        'release(oCredChecks)
        'formref = ""
        'release(formref)
        'If closecon Then
        '    dropconn()
        '        *!*	    oConnection.Close
        '        *!*	    oConnection=""
        '        *!*	    release oConnection
        '        CliScresForm.closeconnection=false
        'End If
        '*endif

    End Sub
    Friend Sub ActionOn_cliname_Text1_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        '*this.refresh
        With oCliScres
            If "" <> Trim(.cliname_Text1.Text) And "" <> Trim(.cliname_Text3.Text) Then
                'With oCliScres.pageframe1
                .Health.Enabled = True
                .Behavior.Enabled = True
                .Skills.Enabled = True
                .SocialWrk.Enabled = True
                .dsm4Diag.Enabled = permitted("DSM4", "SELECT") And permitted("DSM4DIAG", "SELECT") And permitted("ICD9", "SELECT")
                .IncFin.Enabled = True
                .AcctAsset.Enabled = True
                .Supports.Enabled = permitted("ENROLL", "SELECT")
                .Contacts.Enabled = permitted("CONTACTS", "SELECT")
                .TeamMbrs.Enabled = permitted("TEAMMEMB", "SELECT")
                .Meds.Enabled = permitted("MEDS", "SELECT")
                .Sched.Enabled = permitted("SCHEDULE", "SELECT")
                .AssisDev.Enabled = permitted("ASSISDEV", "SELECT")
                'if .not. .page6.enabled
                '    .page6.Gsel1.query = "*"
                'End If
                'endwith()
            Else
                'With oCliScres.pageframe1
                .Health.Enabled = False
                .Behavior.Enabled = False
                .Skills.Enabled = False
                .SocialWrk.Enabled = False
                .dsm4Diag.Enabled = False
                .IncFin.Enabled = False
                .AcctAsset.Enabled = False
                .Supports.Enabled = False
                .Contacts.Enabled = False
                .TeamMbrs.Enabled = False
                .Meds.Enabled = False
                .Sched.Enabled = False
                .AssisDev.Enabled = False
                'endwith()
            End If
            PPSMainForm.text = "The Personal Planning System - " & .cliname_Text1.Text.Trim & (" " & .cliname_Text2.Text.Trim).Trim & " " & .cliname_Text3.Text.Trim
            oCliScres.Text = ReferToCliS & " Served" & " - " & .cliname_Text1.Text.Trim & (" " & .cliname_Text2.Text).TrimEnd & " " & .cliname_Text3.Text.Trim
        End With 'CliScresForm

    End Sub 'ActionOn_cliname_Text1_LostFocus

    Friend Sub ActionOn_cliname_Text2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .cliname_Text2.Text
            ControlBeingChecked = .cliname_Text2
        End With 'oCliScres

    End Sub 'ActionOn_cliname_Text2_GotFocus

    Friend Sub ActionOn_cliname_Text2_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            PPSMainForm.text = "The Personal Planning System - " & .cliname_Text1.Text.Trim & (" " & .cliname_Text2.Text.Trim).Trim & " " & .cliname_Text3.Text.Trim
            oCliScres.Text = ReferToCliS & " Served" & " - " & .cliname_Text1.Text.Trim & (" " & .cliname_Text2.Text).TrimEnd & " " & .cliname_Text3.Text.Trim
        End With 'oCliScres

    End Sub 'ActionOn_cliname_Text2_LostFocus

    Friend Sub ActionOn_cliname_Text3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = False
            TextToCheck = .cliname_Text3.Text
            ControlBeingChecked = .cliname_Text3
        End With 'oCliScres

    End Sub 'ActionOn_cliname_Text3_GotFocus

    Friend Sub ActionOn_cliname_Text3_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        '*this.refresh
        With oCliScres
            If "" <> .cliname_Text1.Text.Trim And "" <> .cliname_Text3.Text.Trim Then
                'With thisform.pageframe1
                .Health.Enabled = True
                .Behavior.Enabled = True
                .Skills.Enabled = True
                .SocialWrk.Enabled = True
                .dsm4Diag.Enabled = permitted("DSM4", "SELECT") And permitted("DSM4DIAG", "SELECT") And permitted("ICD9", "SELECT")
                .IncFin.Enabled = True
                .AcctAsset.Enabled = True
                .Supports.Enabled = permitted("ENROLL", "SELECT")
                .Contacts.Enabled = permitted("CONTACTS", "SELECT")
                .TeamMbrs.Enabled = permitted("TEAMMEMB", "SELECT")
                .Meds.Enabled = permitted("MEDS", "SELECT")
                .Sched.Enabled = permitted("SCHEDULE", "SELECT")
                .AssisDev.Enabled = permitted("ASSISDEV", "SELECT")
            Else
                .Health.Enabled = False
                .Behavior.Enabled = False
                .Skills.Enabled = False
                .SocialWrk.Enabled = False
                .dsm4Diag.Enabled = False
                .IncFin.Enabled = False
                .AcctAsset.Enabled = False
                .Supports.Enabled = False
                .Contacts.Enabled = False
                .TeamMbrs.Enabled = False
                .Meds.Enabled = False
                .Sched.Enabled = False
                .AssisDev.Enabled = False
            End If
            PPSMainForm.text = "The Personal Planning System - " & .cliname_Text1.Text.Trim & (" " & .cliname_Text2.Text.Trim).Trim & " " & .cliname_Text3.Text.Trim
            oCliScres.Text = ReferToCliS & " Served" & " - " & .cliname_Text1.Text.Trim & (" " & .cliname_Text2.Text).TrimEnd & " " & .cliname_Text3.Text.Trim
        End With 'oCliScres

    End Sub 'ActionOn_cliname_Text3_LostFocus

    'Friend Sub ActionOnDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

    '    oCliScres.btnSpellChkr.Enabled = False

    'End Sub 'ActionOnDisableSpellChkr

    Friend Sub ActionOn_sex_Combo_SelectedValueChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            If .sex_Combo.SelectedItem = "Male" Then
                .maid_Label.Visible = False
                .maid_Text.Visible = False
            Else
                .maid_Label.Visible = True
                .maid_Text.Visible = True
            End If 'sex_Combo.SelectedItem = "Male"
        End With 'oCliScres

    End Sub 'ActionOn_sex_Combo_SelectedValueChanged

    Friend Sub ActionOn_clino_Text_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim yn As MsgBoxResult = MsgBoxResult.Yes
        Dim Msg As String = ""

        With oCliScres
            If .clino_Text.Text.Trim <> clino_TextOrigValue And "" <> clino_TextOrigValue.Trim Then
                Msg = ReferToCli & " # has changed." & Chr(13) & "Click Yes to keep changes." & Chr(13) & "Click No to Restore to original value."
                yn = MsgBox(Msg, MsgBoxStyle.YesNo, "Accept Changes?") ' 68)
                If vbNo Then
                    .clino_Text.Text = clino_TextOrigValue
                End If

                'If usersaid = 6 Then
                '    this.refresh()
                '    thisform.pageframe1.page1.clino_text.refresh()
                'Else
                '    this.value = thisform.originalvalue
                '    this.refresh()
                '    thisform.pageframe1.page1.clino_text.refresh()
                'End If

            End If 'clino_Text.Text.Trim <> clino_TextOrigValue And "" <> clino_TextOrigValue.Trim
        End With 'oCliScres

    End Sub 'ActionOn_clino_Text_LostFocus

    Friend Sub ActionOn_clino_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        clino_TextOrigValue = oCliScres.clino_Text.Text.Trim
        oCliScres.btnSpellChkr.Enabled = False

    End Sub 'ActionOn_clino_Text_GotFocus

    Friend Sub ActionOn_clino_Text_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        Dim retval As Boolean = True
        Dim thisclino As String = ""
        Dim daCli2 As New OdbcDataAdapter
        Dim dsCli2 As New DataSet
        Dim RowCli2 As DataRow
        Dim mojo As Integer = 0
        Dim dupecli As Integer = 0
        Dim y As Integer = 0
        Dim yn As MsgBoxResult = MsgBoxResult.Yes

        If "" <> oCliScres.clino_Text.Text.Trim Then
            thisclino = oCliScres.clino_Text.Text.Trim
            'hc=set("COMPATIBLE")
            'set compatible off
            'closeconnect=.f.
            'If VarType(oConnection) <> "O" Then
            If closeconnect = False Then
                getconn()
                closeconnect = True
            End If
            'elog = ""
            Try
                oCmd.CommandText = "select clientno, client_key from clients"
                daCli2.SelectCommand = oCmd
                daCli2.Fill(dsCli2, "Clients2")
            Catch ex As Exception
                MsgBox("Error: Unable to access client's goals - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Client Goals")
            End Try
            If dsCli2.Tables("Clients2").Rows.Count > 0 Then
                ReDim AllCliRay(dsCli2.Tables("Clients2").Rows.Count - 1)
                mojo = 0
                For Each RowCli2 In dsCli2.Tables("Clients2").Rows
                    AllCliRay(mojo).ClientNo = RowCli2("clientno").ToString.Trim
                    AllCliRay(mojo).Client_key = RowCli2("client_key").ToString.Trim
                    AllCliRay(mojo).nClient_key = RowCli2("client_key")
                    mojo = mojo + 1
                Next
            End If
            If closeconnect Then
                'dropconn(oConnection)
                'closeconnect = False
            End If
            dupecli = 0
            For y = 1 To mojo
                If AllCliRay(y).ClientNo = thisclino And openclikey <> AllCliRay(y).nClient_key Then
                    dupecli = dupecli + 1
                End If
            Next
            If dupecli > 0 Then
                yn = MsgBox("Another person has this number." & Chr(13) & "Click 'Yes' to save changes.  Click 'No' to restore.", MsgBoxStyle.YesNo) ' 68)
                If vbNo Then
                    oCliScres.clino_Text.Text = clino_TextOrigValue
                Else
                    retval = True
                    clino_TextOrigValue = oCliScres.clino_Text.Text
                End If
                '          If usersaid = 7 Then
                '              this.value = thisform.originalvalue
                '              thisform.pageframe1.page1.clino_Text.refresh()
                '          End If
                '          If usersaid = 6 Then
                '              retval=.t.
                '              thisform.originalvalue = this.value
                '          End If
            Else
                retval = True
                clino_TextOrigValue = oCliScres.clino_Text.Text
            End If
            If InStr(oCliScres.clino_Text.Text, ";") > 0 Then
                yn = MsgBox("Person's # may not contain semi-colon(;)." & Chr(13) & "Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.YesNo)
                If vbNo Then
                    oCliScres.clino_Text.Text = clino_TextOrigValue
                    'FormCancel.Click()
                Else
                    retval = True
                    clino_TextOrigValue = oCliScres.clino_Text.Text
                End If
            End If
            'this.refresh()
            'thisform.pageframe1.page1.clino_Text.refresh()
        End If
        'Return retval

    End Sub 'ActionOn_clino_Text_Validating

    Friend Sub ActionOnButton2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        'thisform.spellchecker.enabled=.f.
        'this.parent.picturefilename.value = "default.bmp"
        'wcpic = "default.bmp"
        'thisform.deferredupdatecount = thisform.deferredupdatecount + 1
        'dimension thisform.deferredupdates[thisform.deferredupdatecount]
        'thisform.deferredupdates[thisform.deferredupdatecount]='IMAGEUPDATE CLIENTS SET PICTURE="'+trim(wcpic)+'" WHERE CLIENT_KEY='+ltrim(str(thisform.dataray[1,196],12))
        '*thisform.dataray[1,191]=""
        'If VarType(dacliwind) = "O" Then
        '    oldpic = dacliwind.image1.picture
        '    dacliwind.image1.picture = ""
        '    If "" <> oldpic Then
        '        clear(Resources(oldpic))
        '        Erase (oldpic)
        '    End If
        '    dacliwind.image1.picture = oldpic
        'Else
        '    clear(Resources)
        'End If
        'timedmessage("The picture has been removed.", 64)

    End Sub 'ActionOnButton2_Click

    Friend Sub ActionOnButton1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        'thisform.spellchecker.enabled=.f.
        'thispic = this.parent.picturefilename.value
        'wcpic = getfile("bmp,jpg,gif", "Select a Picture")
        'this.parent.picturefilename.value=wcpic &&upper(substr(wcpic,rat("\",wcpic)+1))
        'If "" <> wcpic Then
        '    If isfile(this.parent.picturefilename.value) Then
        '        binstr = filetostr(wcpic)
        '        ct = Len(binstr)
        '        hexresult = Space((ct * 2) + 2)
        '        retval=bin2hex(@binstr,@hexresult,ct)
        '        thisform.dataray[1,191]=subs(trim(this.parent.picturefilename.value),rat('.',trim(this.parent.picturefilename.value))+1)
        '        thisform.deferredupdatecount = thisform.deferredupdatecount + 1
        '        dimension thisform.deferredupdates[thisform.deferredupdatecount]
        '        thisform.deferredupdates[thisform.deferredupdatecount]="UPDATE CLIENTS SET PICTURE="+hexresult+", PICTUREEXT = '"+thisform.dataray[1,191]+"' WHERE CLIENT_KEY="+ltrim(str(thisform.dataray[1,alen(thisform.dataray,2)],12))
        '        if vartype(dacliwind)="O" &&.and. .not. falsealarm
        '            oldpic = dacliwind.image1.picture
        '            dacliwind.image1.picture = ""
        '            If "" <> oldpic Then
        '                clear(Resources(oldpic))
        '            Else
        '                oldpic="temp"+LTRIM(STR(openclikey,15))+"."+thisform.dataray[1,191]
        '            End If
        '            copy file (this.parent.picturefilename.value) to (oldpic)
        '            dacliwind.image1.picture = oldpic
        '            *dacliwind.image1.refresh
        '        Else
        '            oldpic="temp"+LTRIM(STR(thisform.dataray[1,196],15))+"."+thisform.dataray[1,191]
        '            copy file (this.parent.picturefilename.value) to (oldpic)
        '            openpicture = oldpic
        '            clear(Resources)
        '        End If
        '        If "" <> wcpic Then
        '            timedmessage("The picture has been added.", 64)
        '        End If
        '    Else
        '        timedmessage("Could not find the picture file " + Trim(this.parent.picturefilename.value) + ".", 64)
        '    End If
        'Else
        '    this.parent.picturefilename.value = thispic
        'End If

    End Sub 'ActionOnButton1_Click

    Friend Sub ActionOnCheck1_CheckStateChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            If .Check1.CheckState = CheckState.Checked Then
                .Text4.Visible = False
                .Text5.Visible = False
                .Label24.Visible = False
                .Label25.Visible = False
            Else
                .Text4.Visible = True
                .Text5.Visible = True
                .Label24.Visible = True
                .Label25.Visible = True
            End If '.Check1.CheckState = CheckState.Checked
        End With 'oCliScres

        'If Check1.CheckState = True Then
        '    Label24.Visible = True
        '    Text4.Visible = True
        '    Label25.Visible = True
        '    Text5.Visible = True
        '    Text4.Text = ""
        '    Text5.Text = ""
        'Else
        '    Label24.Visible = True
        '    Text4.Visible = True
        '    Label25.Visible = True
        '    Text5.Visible = True
        'End If

    End Sub 'ActionOnCheck1_CheckStateChanged

    Friend Sub ActionOnApplyClick(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres

            Try 'To end the current edit and update the Client dataset
                .BindingContext(dsCli.Tables("Cli")).EndCurrentEdit()
                daCli.Update(dsCli.Tables("Cli"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try 'To end the current edit and update the Client dataset

            Try 'To commit the transaction for Supports
                SupportsTrans.Commit()
                SupportsTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save Enroll changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try 'To commit the transaction for Supports

            Try 'To commit the transaction for Contacts
                Contacts_Trans.Commit()
                Contacts_TransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save Contacts changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try 'To commit the transaction for Contacts

            Try 'To commit the transaction for Team Members
                TeamMbr_Trans.Commit()
                TeamMbr_TransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save Team Member changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try 'To commit the transaction for Team Members

            Try 'To end the current edit and update the Meds dataset
                .BindingContext(ds_Meds.Tables(0)).EndCurrentEdit()
                da_Meds.Update(ds_Meds.Tables(0))

                Try 'To commit the transaction for Meds
                    Meds_Trans.Commit()
                    Meds_TransCommitted = True
                Catch ex As Exception
                    MsgBox("Unable to save Meds changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
                End Try 'To commit the transaction for Meds

            Catch ex As Exception
                MsgBox("Unable to save changes to table Meds! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try ''To end the current edit and update the Meds dataset

            Try 'To end the current edit and update the Assistive Devices dataset
                .BindingContext(ds_Assisdev.Tables(0)).EndCurrentEdit()
                da_Assisdev.Update(ds_Assisdev.Tables(0))

                Try 'To commit the transaction for Assistive Devices
                    Assisdev_Trans.Commit()
                    Assisdev_TransCommitted = True
                Catch ex As Exception
                    MsgBox("Unable to save Assistive Devices changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
                End Try 'To commit the transaction for Assistive Devices

            Catch ex As Exception
                MsgBox("Unable to save changes to table Assisdev! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try ''To end the current edit and update the Assistive Devices dataset

        End With 'oCliScres

    End Sub 'ActionOnApplyClick

    Private Sub RoutineClean(ByVal obj As Object)
        If obj IsNot Nothing Then 'advise from Tom Kroll
            obj.Clear()
            obj.Dispose()
            obj = Nothing
            obj.Dispose()
            obj = Nothing
        End If
    End Sub


    Friend Sub ActionOnCancelClick(ByVal sender As System.Object, ByVal e As System.EventArgs)

        ContainerOpen = False

        'Rollback all database transactions
        '----------------------------------
        SupportsTrans.Rollback()
        Contacts_Trans.Rollback()
        TeamMbr_Trans.Rollback()
        Meds_Trans.Rollback()
        Assisdev_Trans.Rollback()


        ''Clear and dispose of all datasets
        'RoutineClean(dsDSM4Diag)
        'RoutineClean(dsCli)
        'RoutineClean(dsSupports)
        'RoutineClean(ds_Contacts)
        'RoutineClean(ds_TeamMbr)
        'RoutineClean(ds_Meds)
        'RoutineClean(ds_Assisdev)

        'Release all form references
        'oCliScres = Nothing
        'StafForm = Nothing
        'ContactsForm = Nothing
        'CliForm = Nothing

        'Release the database connection
        dropconn(oConnection)

        oCliScres.Visible = False
        PPSmain.PPSDotNet.Form1.ShowCliWin()

    End Sub 'ActionOnCancelClick

    Friend Sub ActionOnOkClick(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres

            Try 'To end the current edit and update the Client dataset
                .BindingContext(dsCli.Tables("Cli")).EndCurrentEdit()
                daCli.Update(dsCli.Tables("Cli"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try 'To end the current edit and update the Client dataset

            Try 'To commit the transaction for Supports
                SupportsTrans.Commit()
                SupportsTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save Enroll changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try 'To commit the transaction for Supports

            Try 'To commit the transaction for Contacts
                Contacts_Trans.Commit()
                Contacts_TransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save Contacts changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try 'To commit the transaction for Contacts

            Try 'To commit the transaction for Team Members
                TeamMbr_Trans.Commit()
                TeamMbr_TransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save Team Member changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try 'To commit the transaction for Team Members

            Try 'To end the current edit and update the Meds dataset
                .BindingContext(ds_Meds.Tables(0)).EndCurrentEdit()
                da_Meds.Update(ds_Meds.Tables(0))

                Try 'To commit the transaction for Meds
                    Meds_Trans.Commit()
                    Meds_TransCommitted = True
                Catch ex As Exception
                    MsgBox("Unable to save Meds changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
                End Try 'To commit the transaction for Meds

            Catch ex As Exception
                MsgBox("Unable to save changes to table Meds! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try ''To end the current edit and update the Meds dataset

            Try 'To end the current edit and update the Assistive Devices dataset
                .BindingContext(ds_Assisdev.Tables(0)).EndCurrentEdit()
                da_Assisdev.Update(ds_Assisdev.Tables(0))

                Try 'To commit the transaction for Assistive Devices
                    Assisdev_Trans.Commit()
                    Assisdev_TransCommitted = True
                Catch ex As Exception
                    MsgBox("Unable to save Assistive Devices changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
                End Try 'To commit the transaction for Assistive Devices

            Catch ex As Exception
                MsgBox("Unable to save changes to table Assisdev! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try ''To end the current edit and update the Assistive Devices dataset

        End With 'oCliScres

        ''Clear and dispose of all datasets
        'dsDSM4Diag.Clear()
        'dsDSM4Diag.Dispose()
        'dsDSM4Diag = Nothing
        'daDSM4Diag.Dispose()
        'daDSM4Diag = Nothing

        'dsCli.Clear()
        'dsCli.Dispose()
        'dsCli = Nothing
        'daCli.Dispose()
        'daCli = Nothing

        'dsSupports.Clear()
        'dsSupports.Dispose()
        'dsSupports = Nothing
        'daSupports.Dispose()
        'daSupports = Nothing

        'ds_Contacts.Clear()
        'ds_Contacts.Dispose()
        'ds_Contacts = Nothing
        'da_Contacts.Dispose()
        'da_Contacts = Nothing

        'ds_TeamMbr.Clear()
        'ds_TeamMbr.Dispose()
        'ds_TeamMbr = Nothing
        'da_TeamMbr.Dispose()
        'da_TeamMbr = Nothing

        'ds_Meds.Clear()
        'ds_Meds.Dispose()
        'ds_Meds = Nothing
        'da_Meds.Dispose()
        'da_Meds = Nothing

        'ds_Assisdev.Clear()
        'ds_Assisdev.Dispose()
        'ds_Assisdev = Nothing
        'da_Assisdev.Dispose()
        'da_Assisdev = Nothing

        ''Release all form references
        'oCliScres = Nothing
        'StafForm = Nothing
        'ContactsForm = Nothing
        'CliForm = Nothing

        'Release the database connection
        dropconn(oConnection)

        ContainerOpen = False
        oCliScres.Visible = False
        PPSmain.PPSDotNet.Form1.ShowCliWin()

    End Sub 'ActionOnOkClick

    Friend Sub ActionOnContacts_Enter(ByVal sender As Object, ByVal e As System.EventArgs)

        '**  This works, but not well **

        'Dim daContacts As New OdbcDataAdapter
        'Dim ds_Contacts As New DataSet
        'Dim ContactRow As DataRow
        'Dim tq As String
        'If closeconnect = False Then
        '    getconn()
        '    closeconnect = True
        'End If
        'tq = "select contact, address, address2, city, state, zip, ssn, guardian, emergency, hphone, wphone, relation, dob, notes, nxtofkin, pager, client_key, contac_key from contacts where client_key = "
        'tq = tq & key2use.ToString.Trim & "order by contact"
        'oCmd.CommandText = tq
        'daContacts.SelectCommand = oCmd
        'Try
        '    daContacts.Fill(ds_Contacts, "Contacts")
        'Catch ex As Exception
        '    MsgBox("Error: Unable to access Contacts for Client = " & key2use.ToString.Trim & " - " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly, "Select from Sysinfo")
        'Finally
        '    dropconn(oConnection)
        '    closeconnect = False
        'End Try
        ''  0. contact, 
        ''  1. address
        ''  2. address2, 
        ''  3. city, 
        ''  4. state, 
        ''  5. zip, 
        ''  6. ssn, 
        ''  7. guardian, 
        ''  8. emergency, 
        ''  9. hphone, 
        '' 10. wphone, 
        '' 11. relation, 
        '' 12. dob, 
        '' 13. notes, 
        '' 14. nxtofkin, 
        '' 15. pager, 
        '' 16. client_key, 
        '' 17. contac_key)
        'DataGrid1.SetDataBinding(ds_Contacts, "Contacts")
        'DataGrid1.DataSource = ds_Contacts
        '' Add a new DataColumn to the DataTable.
        'Dim ts1 As New DataGridTableStyle
        'ts1.MappingName = "Contacts"
        'Dim myDataCol As New DataGridTextBoxColumn
        'myDataCol.HeaderText = "Contact"
        'myDataCol.MappingName = "contact"
        'myDataCol.Width = Me.DataGrid1.Width
        'ts1.GridColumnStyles.Add(myDataCol)
        'Dim myDataCol2 As New DataGridTextBoxColumn
        'DataGrid1.TableStyles.Add(ts1)
        'Freshen_textboxes(ds_Contacts)

    End Sub 'ActionOnContacts_Enter

    Friend Sub ActionOnTabControl1_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            'If .TabControl1.SelectedTab.Name.Trim Is "KeyInfo" Then
            '    'MsgBox("KeyInfo tab selected", MsgBoxStyle.OKOnly, )
            'ElseIf .TabControl1.SelectedTab.Name.Trim Is "Health" Then
            '    'MsgBox("Health tab selected", MsgBoxStyle.OKOnly, )
            'ElseIf .TabControl1.SelectedTab.Name.Trim Is "Behavior" Then
            '    'MsgBox("Behavior tab selected", MsgBoxStyle.OKOnly, )
            'ElseIf .TabControl1.SelectedTab.Name.Trim Is "Skills" Then
            '    'MsgBox("Skills tab selected", MsgBoxStyle.OKOnly, )
            'ElseIf .TabControl1.SelectedTab.Name.Trim Is "SocialWrk" Then
            '    'MsgBox("SocialWrk tab selected", MsgBoxStyle.OKOnly, )
            'ElseIf .TabControl1.SelectedTab.Name.Trim Is "dsm4Diag" Then
            '    'MsgBox("dsm4Diag tab selected", MsgBoxStyle.OKOnly, )
            'ElseIf .TabControl1.SelectedTab.Name.Trim Is "IncFin" Then
            '    'MsgBox("IncFin tab selected", MsgBoxStyle.OkOnly, )
            'ElseIf .TabControl1.SelectedTab.Name.Trim Is "AcctAsset" Then
            '    'MsgBox("AcctAsset tab selected", MsgBoxStyle.OkOnly, )
            'ElseIf .TabControl1.SelectedTab.Name.Trim Is "Supports" Then
            '    'Populate_Supports()
            '    'Freshen_Supports_textboxes(dsSupports)
            'ElseIf .TabControl1.SelectedTab.Name.Trim Is "Contacts" Then
            '    'Populate_Contacts()
            '    'Freshen_Contacts_textboxes(ds_Contacts)
            'ElseIf .TabControl1.SelectedTab.Name.Trim Is "TeamMbrs" Then
            '    'MsgBox("TeamMbrs tab selected", MsgBoxStyle.OKOnly, )
            'ElseIf .TabControl1.SelectedTab.Name.Trim Is "Meds" Then
            '    'MsgBox("Meds tab selected", MsgBoxStyle.OKOnly, )
            'ElseIf .TabControl1.SelectedTab.Name.Trim Is "Sched" Then
            '    'MsgBox("Sched tab selected", MsgBoxStyle.OkOnly, )
            'ElseIf .TabControl1.SelectedTab.Name.Trim Is "AssisDev" Then
            '    'MsgBox("AssivDev tab selected", MsgBoxStyle.OKOnly, )
            'End If
        End With 'oCliScres
    End Sub 'ActionOnTabControl1_SelectedIndexChanged
    Private Sub GetDSM4Diag()
        Dim dtq As String
        If closeconnect = False Then
            getconn()
            closeconnect = True
        End If
        dtq = "select datename(month,as_date)+' '+datename(day,as_date)+', '+datename(year,as_date) as as_date, dsm4axis1, dsm4axis2, dsm4axis3, dsm4axis4, dsm4axis5, dsm4sofa, dsm4_key from dsm4diag where client_key=" + key2use.ToString.Trim + "order by as_date"
        Try
            oCmd.CommandText = dtq
            daDSM4Diag.SelectCommand = oCmd
            daDSM4Diag.Fill(dsDSM4Diag, "DSM4Diag")
            oCliScres.GSel3.DataGrid.DataSource = dsDSM4Diag.Tables(0)
        Catch ex As Exception
            MsgBox("Error: Unable to access client's DSM Diagnosis - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select DSM4DIAG")
        Finally
            'dropconn(oConnection)
            'closeconnect = False
        End Try
    End Sub
    Private Sub StartSupportsTransaction()
        GetSupportsConnection()
        SupportsTrans = SupportsConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        SupportsCmd.Transaction = SupportsTrans
        SupportsTransCommitted = False
    End Sub
    Private Sub Populate_Supports()
        'Populate Supports info
        Dim stq As String
        If SupportsTransCommitted Then
            StartSupportsTransaction()
        End If
        'If closeconnect = False Then
        '    getconn()
        '    closeconnect = True
        'End If

        ' 0. title, 
        ' 1. provider, 
        ' 2. start, 
        ' 3. endd, 
        ' 4. ru, 
        ' 5. progloc, 
        ' 6. reascomp, 
        ' 7. status, 
        ' 8. progtype, 
        ' 9. code1, 
        '10. code2, 
        '11. code3, 
        '12. notes, 
        '13. enroll.resp_key, 
        '14. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,
        '15. client_key,
        '16. subtitle,
        '16. enroll_key 

        stq = "select title, provider, start, endd, ru, progloc, reascomp, status, progtype, code1, code2, code3, notes, enroll.resp_key, rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,client_key, subtitle, enroll_key from enroll left outer join staff on enroll.resp_key=staff.staff_key where client_key=" & key2use.ToString.Trim & " order by start"
        Try
            SupportsCmd.CommandText = stq
            daSupports.SelectCommand = SupportsCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daSupports)
            daSupports.Fill(dsSupports, "Supports")
            'DataGrid2.DataSource = dsSupports.Tables(0)
            Try
                daSupports.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert command for Enroll", MsgBoxStyle.OkOnly)
            End Try
            Try
                daSupports.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                Dim tq As String
                tq = "UPDATE ENROLL SET TITLE=?, PROVIDER=?, START=?, ENDD=?, RU=?, PROGLOC=?, REASCOMP=?, STATUS=?, PROGTYPE=?, CODE1=?, CODE2=?, CODE3=?, NOTES=?, RESP_KEY=?, CLIENT_KEY=?, SUBTITLE=?, ENROLL_KEY=? "

                daSupports.UpdateCommand = New OdbcCommand(tq, SupportsConnection)
                ' 0. TITLE, 
                daSupports.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                daSupports.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                ' 1. PROVIDER, 
                daSupports.UpdateCommand.Parameters.Add("@PROVIDER", OdbcType.Char)
                daSupports.UpdateCommand.Parameters(1).SourceColumn = "PROVIDER"
                ' 2. START, 
                daSupports.UpdateCommand.Parameters.Add("@START", OdbcType.DateTime)
                daSupports.UpdateCommand.Parameters(2).SourceColumn = "START"
                ' 3. ENDD, 
                daSupports.UpdateCommand.Parameters.Add("@ENDD", OdbcType.DateTime)
                daSupports.UpdateCommand.Parameters(3).SourceColumn = "ENDD"
                ' 4. RU, 
                daSupports.UpdateCommand.Parameters.Add("@RU", OdbcType.Char)
                daSupports.UpdateCommand.Parameters(4).SourceColumn = "RU"
                ' 5. PROGLOC, 
                daSupports.UpdateCommand.Parameters.Add("@PROGLOC", OdbcType.Char)
                daSupports.UpdateCommand.Parameters(5).SourceColumn = "PROGLOC"
                ' 6. REASCOMP, 
                daSupports.UpdateCommand.Parameters.Add("@REASCOMP", OdbcType.Char)
                daSupports.UpdateCommand.Parameters(6).SourceColumn = "REASCOMP"
                ' 7. STATUS, 
                daSupports.UpdateCommand.Parameters.Add("@STATUS", OdbcType.Char)
                daSupports.UpdateCommand.Parameters(7).SourceColumn = "STATUS"
                ' 8. PROGTYPE, 
                daSupports.UpdateCommand.Parameters.Add("@PROGTYPE", OdbcType.Char)
                daSupports.UpdateCommand.Parameters(8).SourceColumn = "PROGTYPE"
                ' 9. CODE1, 
                daSupports.UpdateCommand.Parameters.Add("@CODE1", OdbcType.Char)
                daSupports.UpdateCommand.Parameters(9).SourceColumn = "CODE1"
                '10. CODE2, 
                daSupports.UpdateCommand.Parameters.Add("@CODE2", OdbcType.Char)
                daSupports.UpdateCommand.Parameters(10).SourceColumn = "CODE2"
                '11. CODE3, 
                daSupports.UpdateCommand.Parameters.Add("@CODE3", OdbcType.Char)
                daSupports.UpdateCommand.Parameters(11).SourceColumn = "CODE3"
                '12. NOTES, 
                daSupports.UpdateCommand.Parameters.Add("@NOTES", OdbcType.Char)
                daSupports.UpdateCommand.Parameters(12).SourceColumn = "NOTES"
                '13. RESP_KEY, 
                daSupports.UpdateCommand.Parameters.Add("@RESP_KEY", OdbcType.Int)
                daSupports.UpdateCommand.Parameters(13).SourceColumn = "RESP_KEY"
                '15. CLIENT_KEY,
                daSupports.UpdateCommand.Parameters.Add("@CLIENT_KEY", OdbcType.Int)
                daSupports.UpdateCommand.Parameters(14).SourceColumn = "CLIENT_KEY"
                '16. ENROLL_KEY 
                daSupports.UpdateCommand.Parameters.Add("@SUBTITLE", OdbcType.Char)
                daSupports.UpdateCommand.Parameters(15).SourceColumn = "SUBTITLE"
                daSupports.UpdateCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                daSupports.UpdateCommand.Parameters(16).SourceColumn = "ENROLL_KEY"
                daSupports.UpdateCommand.Transaction = daSupports.InsertCommand.Transaction

            End Try
            Try
                daSupports.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daSupports.DeleteCommand = New OdbcCommand("DELETE ENROLL WHERE ENROLL_KEY = ?", SupportsConnection)
                daSupports.DeleteCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                daSupports.DeleteCommand.Parameters(0).Value = "SERVOBJ_KEY"
                daSupports.DeleteCommand.Transaction = daSupports.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access client's supports - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select enroll")
        Finally
            'dropconn(oConnection)
            'closeconnect = False
        End Try

        'Freshen_Supports_textboxes(dsSupports)

    End Sub
    Private Function GetSupportsConnection() As OdbcConnection
        Try
            SupportsConnection.Open()
            SupportsCmd = SupportsConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return SupportsConnection
    End Function
    Private Function Get_Contacts_Connection() As OdbcConnection
        Try
            Contacts_Connection.Open()
            Contacts_Cmd = Contacts_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return Contacts_Connection
    End Function
    Private Sub StartContactsTransaction()
        Get_Contacts_Connection()
        Contacts_Trans = Contacts_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
        Contacts_Cmd.Transaction = Contacts_Trans
        Contacts_TransCommitted = False
    End Sub
    Private Sub Load_Contacts_Data()
        Dim tq As String
        tq = "select contact, address, address2, city, state, zip, ssn, guardian, emergency, hphone, wphone, relation, dob, notes, nxtofkin, pager, client_key, cellphone, email, contactmethod, isnull( (select item from piklist where ltrim(fieldd) = 'SPARC.GUARDIAN_TYPE' and rtrim(ltrim(code)) = rtrim(ltrim(gdntype)) ),'') as gdntypedesc, gdnapptdate, selseqno, gdntype, gdnexpdate, contac_key from contacts where client_key = "
        tq = tq & key2use.ToString.Trim & "order by contact"
        '  0. contact, 
        '  1. address
        '  2. address2, 
        '  3. city, 
        '  4. state, 
        '  5. zip, 
        '  6. ssn, 
        '  7. guardian, 
        '  8. emergency, 
        '  9. hphone, 
        ' 10. wphone, 
        ' 11. relation, 
        ' 12. dob, 
        ' 13. notes, 
        ' 14. nxtofkin, 
        ' 15. pager, 
        ' 16. client_key,
        ' 17. cellphone,
        ' 18. email,
        ' 19. contactmethod,
        ' 20. gdntypedesc,
        ' 21. gdnapptdate,
        ' 22. selseqno,
        ' 23. gdntype,
        ' 24. gdnexpdate,
        ' 25. contac_key

        If Contacts_TransCommitted Then
            StartContactsTransaction()
        End If

        'Add Green List here

        Try
            Contacts_Cmd.CommandText = tq
            da_Contacts.SelectCommand = Contacts_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_Contacts)
            da_Contacts.Fill(ds_Contacts, "Contacts")
            Try
                da_Contacts.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert command for Contacts", MsgBoxStyle.OkOnly)
            End Try
            Try
                da_Contacts.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create Update Command for Contacts")
                'Dim tq As String
                'tq = "UPDATE ENROLL SET TITLE=?, PROVIDER=?, ENROLL_KEY=? "

                'da_Contacts.UpdateCommand = New OdbcCommand(tq, Contacts_Connection)
                ' 0. TITLE, 
                'da_Contacts.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                'da_Contacts.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                ' 1. PROVIDER, 
                'da_Contacts.UpdateCommand.Parameters.Add("@PROVIDER", OdbcType.Char)
                'da_Contacts.UpdateCommand.Parameters(1).SourceColumn = "PROVIDER"
                ' 2. START, 
                'da_Contacts.UpdateCommand.Parameters.Add("@START", OdbcType.DateTime)
                'da_Contacts.UpdateCommand.Parameters(2).SourceColumn = "START"
                'da_Contacts.UpdateCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                'da_Contacts.UpdateCommand.Parameters(16).SourceColumn = "ENROLL_KEY"
                'da_Contacts.UpdateCommand.Transaction = da_Contacts.InsertCommand.Transaction

            End Try
            Try
                da_Contacts.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Unable to create Delete Command for Contacts")
                'da_Contacts.DeleteCommand = New OdbcCommand("DELETE Contacts WHERE Contacts_KEY = ?", Contacts_Connection)
                'da_Contacts.DeleteCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                'da_Contacts.DeleteCommand.Parameters(0).Value = "SERVOBJ_KEY"
                'da_Contacts.DeleteCommand.Transaction = da_Contacts.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Contacts - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select enroll")
        End Try

    End Sub
    Private Sub StartTeamMbrTransaction()
        Get_TeamMbr_Connection()
        TeamMbr_Trans = TeamMbr_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
        TeamMbr_Cmd.Transaction = TeamMbr_Trans
        TeamMbr_TransCommitted = False
    End Sub
    Private Sub Load_TeamMbr_Data()
        Dim tq As String

        If TeamMbr_TransCommitted Then
            StartTeamMbrTransaction()
        End If

        ' 0. substring(rtrim(contacts.contact)+space(35),1,35) as fullname,
        ' 1. contacts.contact,
        ' 2. space(16) as llast,
        ' 3. space(16) as ffirst,
        ' 4. space(16) as middle,
        ' 5. substring(contacts.relation+space(32),1,32) as role, 
        ' 6. Contacts.address, 
        ' 7. Contacts.address2,
        ' 8. contacts.city,
        ' 9. contacts.state,
        '10. contacts.zip,
        '11. contacts.hphone as phone,
        '12. otherimpor,
        '13. teammemb.staff_key,
        '14. teammemb.contac_key,
        '15. teammemb.team_key 


        tq = "select substring(rtrim(contacts.contact)+space(35),1,35) as fullname,contacts.contact,space(16) as llast,space(16) as ffirst,space(16) as middle,substring(contacts.relation+space(32),1,32) as role, contacts.address, contacts.address2,"
        tq = tq + "contacts.city,contacts.state,contacts.zip,contacts.hphone as phone,otherimpor,teammemb.staff_key,teammemb.contac_key,teammemb.team_key from teammemb join contacts on teammemb.contac_key=contacts.contac_key where "
        tq = tq + "teammemb.staff_key=0 and teammemb.client_key=" + openclikey.ToString.Trim + "union all select substring(rtrim(ffirst) +' '+ rtrim(middle) +' '+ rtrim(llast)+space(35),1,35) as fullname,space(35) as contact,llast,ffirst,middle,"
        tq = tq + "role,address,address2 as bogas,city,state,zip,phone,otherimpor,teammemb.staff_key,teammemb.contac_key,teammemb.team_key from teammemb where teammemb.contac_key=0 and teammemb.client_key='" + openclikey.ToString.Trim + "'"
        tq = tq + " order by fullname"

        'dimension this.dontpostcol[1,this.postcols]
        'this.dontpostcol[1]=.t.

        Try
            TeamMbr_Cmd.CommandText = tq
            da_TeamMbr.SelectCommand = TeamMbr_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_TeamMbr)
            da_TeamMbr.Fill(ds_TeamMbr, "TeamMbr")
            Try
                da_TeamMbr.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                tq = "INSERT TEAMMEMB (CONTACT, LLAST, FFIRST, MIDDLE, ROLE, ADDRESS, ADDRESS2, CITY, STATE, ZIP, HPHONE, OTHERIMPOR, STAFF_KEY, CONTAC_KEY, TEAM_KEY ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)"
                da_TeamMbr.InsertCommand = New OdbcCommand(tq, TeamMbr_Connection)
                'CONTACT,
                da_TeamMbr.InsertCommand.Parameters.Add("@CONTACT", OdbcType.Char)
                da_TeamMbr.InsertCommand.Parameters(0).SourceColumn = "CONTACT"
                'LLAST,
                da_TeamMbr.InsertCommand.Parameters.Add("@LLAST", OdbcType.Char)
                da_TeamMbr.InsertCommand.Parameters(1).SourceColumn = "LLAST"
                'FFIRST,
                da_TeamMbr.InsertCommand.Parameters.Add("@FFIRST", OdbcType.Char)
                da_TeamMbr.InsertCommand.Parameters(2).SourceColumn = "FFIRST"
                'MIDDLE,
                da_TeamMbr.InsertCommand.Parameters.Add("@MIDDLE", OdbcType.Char)
                da_TeamMbr.InsertCommand.Parameters(3).SourceColumn = "MIDDLE"
                'ROLE, 
                da_TeamMbr.InsertCommand.Parameters.Add("@ROLE", OdbcType.Char)
                da_TeamMbr.InsertCommand.Parameters(4).SourceColumn = "ROLE"
                'ADDRESS, 
                da_TeamMbr.InsertCommand.Parameters.Add("@ADDRESS", OdbcType.Char)
                da_TeamMbr.InsertCommand.Parameters(5).SourceColumn = "ADDRESS"
                'ADDRESS2,
                da_TeamMbr.InsertCommand.Parameters.Add("@ADDRESS2", OdbcType.Char)
                da_TeamMbr.InsertCommand.Parameters(6).SourceColumn = "ADDRESS2"
                'CITY,
                da_TeamMbr.InsertCommand.Parameters.Add("@CITY", OdbcType.Char)
                da_TeamMbr.InsertCommand.Parameters(7).SourceColumn = "CITY"
                'STATE,
                da_TeamMbr.InsertCommand.Parameters.Add("@STATE", OdbcType.Char)
                da_TeamMbr.InsertCommand.Parameters(8).SourceColumn = "STATE"
                'ZIP,
                da_TeamMbr.InsertCommand.Parameters.Add("@ZIP", OdbcType.Char)
                da_TeamMbr.InsertCommand.Parameters(9).SourceColumn = "ZIP"
                'HPHONE,
                da_TeamMbr.InsertCommand.Parameters.Add("@HPHONE", OdbcType.Char)
                da_TeamMbr.InsertCommand.Parameters(10).SourceColumn = "HPHONE"
                'OTHERIMPOR,
                da_TeamMbr.InsertCommand.Parameters.Add("@OTHERIMPOR", OdbcType.Bit)
                da_TeamMbr.InsertCommand.Parameters(11).SourceColumn = "OTHERIMPOR"
                'STAFF_KEY,
                da_TeamMbr.InsertCommand.Parameters.Add("@STAFF_KEY", OdbcType.Int)
                da_TeamMbr.InsertCommand.Parameters(12).SourceColumn = "STAFF_KEY"
                'CONTAC_KEY,
                da_TeamMbr.InsertCommand.Parameters.Add("@CONTAC_KEY", OdbcType.Int)
                da_TeamMbr.InsertCommand.Parameters(13).SourceColumn = "TITCONTAC_KEYLE"
                'TEAM_KEY 
                da_TeamMbr.InsertCommand.Parameters.Add("@TEAM_KEY", OdbcType.Int)
                da_TeamMbr.InsertCommand.Parameters(14).SourceColumn = "TEAM_KEY"
                da_TeamMbr.InsertCommand.Transaction = da_TeamMbr.SelectCommand.Transaction
            End Try
            Try
                da_TeamMbr.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "UPDATE TEAMMEMB SET CONTACT=?,LLAST=?,FFIRST=?,MIDDLE=?,ROLE=?, ADDRESS=?, ADDRESS2=?,CITY=?,STATE=?,ZIP=?,HPHONE=?,OTHERIMPOR=?,STAFF_KEY=?,CONTAC_KEY=? WHERE TEAM_KEY=? "

                da_TeamMbr.UpdateCommand = New OdbcCommand(tq, TeamMbr_Connection)
                da_TeamMbr.UpdateCommand.Parameters.Add("@CONTACT", OdbcType.Char)
                da_TeamMbr.UpdateCommand.Parameters(0).SourceColumn = "CONTACT"
                'LLAST,
                da_TeamMbr.UpdateCommand.Parameters.Add("@LLAST", OdbcType.Char)
                da_TeamMbr.UpdateCommand.Parameters(1).SourceColumn = "LLAST"
                'FFIRST,
                da_TeamMbr.UpdateCommand.Parameters.Add("@FFIRST", OdbcType.Char)
                da_TeamMbr.UpdateCommand.Parameters(2).SourceColumn = "FFIRST"
                'MIDDLE,
                da_TeamMbr.UpdateCommand.Parameters.Add("@MIDDLE", OdbcType.Char)
                da_TeamMbr.UpdateCommand.Parameters(3).SourceColumn = "MIDDLE"
                'ROLE, 
                da_TeamMbr.UpdateCommand.Parameters.Add("@ROLE", OdbcType.Char)
                da_TeamMbr.UpdateCommand.Parameters(4).SourceColumn = "ROLE"
                'ADDRESS, 
                da_TeamMbr.UpdateCommand.Parameters.Add("@ADDRESS", OdbcType.Char)
                da_TeamMbr.UpdateCommand.Parameters(5).SourceColumn = "ADDRESS"
                'ADDRESS2,
                da_TeamMbr.UpdateCommand.Parameters.Add("@ADDRESS2", OdbcType.Char)
                da_TeamMbr.UpdateCommand.Parameters(6).SourceColumn = "ADDRESS2"
                'CITY,
                da_TeamMbr.UpdateCommand.Parameters.Add("@CITY", OdbcType.Char)
                da_TeamMbr.UpdateCommand.Parameters(7).SourceColumn = "CITY"
                'STATE,
                da_TeamMbr.UpdateCommand.Parameters.Add("@STATE", OdbcType.Char)
                da_TeamMbr.UpdateCommand.Parameters(8).SourceColumn = "STATE"
                'ZIP,
                da_TeamMbr.UpdateCommand.Parameters.Add("@ZIP", OdbcType.Char)
                da_TeamMbr.UpdateCommand.Parameters(9).SourceColumn = "ZIP"
                'HPHONE,
                da_TeamMbr.UpdateCommand.Parameters.Add("@HPHONE", OdbcType.Char)
                da_TeamMbr.UpdateCommand.Parameters(10).SourceColumn = "HPHONE"
                'OTHERIMPOR,
                da_TeamMbr.UpdateCommand.Parameters.Add("@OTHERIMPOR", OdbcType.Bit)
                da_TeamMbr.UpdateCommand.Parameters(11).SourceColumn = "OTHERIMPOR"
                'STAFF_KEY,
                da_TeamMbr.UpdateCommand.Parameters.Add("@STAFF_KEY", OdbcType.Int)
                da_TeamMbr.UpdateCommand.Parameters(12).SourceColumn = "STAFF_KEY"
                'CONTAC_KEY,
                da_TeamMbr.UpdateCommand.Parameters.Add("@CONTAC_KEY", OdbcType.Int)
                da_TeamMbr.UpdateCommand.Parameters(13).SourceColumn = "TITCONTAC_KEYLE"
                'TEAM_KEY 
                da_TeamMbr.UpdateCommand.Parameters.Add("@TEAM_KEY", OdbcType.Int)
                da_TeamMbr.UpdateCommand.Parameters(14).SourceColumn = "TEAM_KEY"
                da_TeamMbr.UpdateCommand.Transaction = da_TeamMbr.InsertCommand.Transaction

            End Try
            Try
                da_TeamMbr.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                da_TeamMbr.DeleteCommand = New OdbcCommand("DELETE TEAMMEMB WHERE TEAM_KEY = ?", TeamMbr_Connection)
                da_TeamMbr.DeleteCommand.Parameters.Add("@TEAM_KEY", OdbcType.Int)
                da_TeamMbr.DeleteCommand.Parameters(0).Value = "TEAM_KEY"
                da_TeamMbr.DeleteCommand.Transaction = da_TeamMbr.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access TeamMbr - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select enroll")
        End Try
    End Sub
    Private Function Get_TeamMbr_Connection() As OdbcConnection
        Try
            TeamMbr_Connection.Open()
            TeamMbr_Cmd = TeamMbr_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for TeamMbr table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return TeamMbr_Connection
    End Function
    Private Sub StartMedsTransaction()
        Get_Meds_Connection()
        Meds_Trans = Meds_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
        Meds_Cmd.Transaction = Meds_Trans
        Meds_TransCommitted = False
    End Sub
    Private Sub Load_Meds_Data()
        Dim tq As String

        If Meds_TransCommitted Then
            StartMedsTransaction()
        End If

        ' 0. medicine,
        ' 1. start,
        ' 2. endd,
        ' 3. freq,
        ' 4. route,
        ' 5. dosage,
        ' 6. mdprescrib,
        ' 7. psychotrop,
        ' 8. mdphone,
        ' 9. mdfax,
        '10. precount,
        '11. lastcount,
        '12. countdate,
        '13. generic,
        '14. timeday,
        '15. reason4,
        '16. seffects,
        '17. notes,
        '18. antidepress,
        '19. client_key,
        '20. meds_key 

        tq = "select medicine,start,endd,freq,route,dosage,mdprescrib,psychotrop,mdphone,mdfax,precount,lastcount,countdate,generic,timeday,reason4,seffects,notes,antidepress,client_key,meds_key from meds where client_key=" + openclikey.ToString.Trim
        tq = tq + "order by start"

        Try
            Meds_Cmd.CommandText = tq
            da_Meds.SelectCommand = Meds_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_Meds)
            da_Meds.Fill(ds_Meds, "Meds")
            Try
                da_Meds.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert command for Meds", MsgBoxStyle.OkOnly)
            End Try
            Try
                da_Meds.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create Update Command for Meds")
                'Dim tq As String
                'tq = "UPDATE ENROLL SET TITLE=?, PROVIDER=?, ENROLL_KEY=? "

                'da_Meds.UpdateCommand = New OdbcCommand(tq, Meds_Connection)
                ' 0. TITLE, 
                'da_Meds.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                'da_Meds.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                ' 1. PROVIDER, 
                'da_Meds.UpdateCommand.Parameters.Add("@PROVIDER", OdbcType.Char)
                'da_Meds.UpdateCommand.Parameters(1).SourceColumn = "PROVIDER"
                ' 2. START, 
                'da_Meds.UpdateCommand.Parameters.Add("@START", OdbcType.DateTime)
                'da_Meds.UpdateCommand.Parameters(2).SourceColumn = "START"
                'da_Meds.UpdateCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                'da_Meds.UpdateCommand.Parameters(16).SourceColumn = "ENROLL_KEY"
                'da_Meds.UpdateCommand.Transaction = da_Meds.InsertCommand.Transaction

            End Try
            Try
                da_Meds.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Unable to create Delete Command for Meds")
                'da_Meds.DeleteCommand = New OdbcCommand("DELETE Meds WHERE Meds_KEY = ?", Meds_Connection)
                'da_Meds.DeleteCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                'da_Meds.DeleteCommand.Parameters(0).Value = "SERVOBJ_KEY"
                'da_Meds.DeleteCommand.Transaction = da_Meds.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Meds - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select enroll")
        End Try
    End Sub
    Private Function Get_Meds_Connection() As OdbcConnection
        Try
            Meds_Connection.Open()
            Meds_Cmd = Meds_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Meds table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return Meds_Connection
    End Function
    Private Sub StartAssisdevTransaction()
        Get_Assisdev_Connection()
        Assisdev_Trans = Assisdev_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
        Assisdev_Cmd.Transaction = Assisdev_Trans
        Assisdev_TransCommitted = False
    End Sub
    Private Sub Load_Assisdev_Data()
        Dim tq As String

        If Assisdev_TransCommitted Then
            StartAssisdevTransaction()
        End If

        '0. devicetype, 
        '1. domainn, 
        '2. namenumber, 
        '3. replaclife, 
        '4. mainttype, 
        '5. maintsched, 
        '6. how2get1, 
        '7. status, 
        '8. assisdev_key()

        tq = "select devicetype, domainn, namenumber, replaclife, mainttype, maintsched, how2get1, status, assisdev_key from assisdev where client_key=" + openclikey.ToString.Trim + "order by devicetype"
        Try
            Assisdev_Cmd.CommandText = tq
            da_Assisdev.SelectCommand = Assisdev_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_Assisdev)
            da_Assisdev.Fill(ds_Assisdev, "Assisdev")
            Try
                da_Assisdev.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert command for Assisdev", MsgBoxStyle.OkOnly)
            End Try
            Try
                da_Assisdev.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create Update Command for Assisdev")
                'Dim tq As String
                'tq = "UPDATE ENROLL SET TITLE=?, PROVIDER=?, ENROLL_KEY=? "

                'da_Assisdev.UpdateCommand = New OdbcCommand(tq, Assisdev_Connection)
                ' 0. TITLE, 
                'da_Assisdev.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                'da_Assisdev.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                ' 1. PROVIDER, 
                'da_Assisdev.UpdateCommand.Parameters.Add("@PROVIDER", OdbcType.Char)
                'da_Assisdev.UpdateCommand.Parameters(1).SourceColumn = "PROVIDER"
                ' 2. START, 
                'da_Assisdev.UpdateCommand.Parameters.Add("@START", OdbcType.DateTime)
                'da_Assisdev.UpdateCommand.Parameters(2).SourceColumn = "START"
                'da_Assisdev.UpdateCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                'da_Assisdev.UpdateCommand.Parameters(16).SourceColumn = "ENROLL_KEY"
                'da_Assisdev.UpdateCommand.Transaction = da_Assisdev.InsertCommand.Transaction

            End Try
            Try
                da_Assisdev.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Unable to create Delete Command for Assisdev")
                'da_Assisdev.DeleteCommand = New OdbcCommand("DELETE Assisdev WHERE Assisdev_KEY = ?", Assisdev_Connection)
                'da_Assisdev.DeleteCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                'da_Assisdev.DeleteCommand.Parameters(0).Value = "SERVOBJ_KEY"
                'da_Assisdev.DeleteCommand.Transaction = da_Assisdev.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Assisdev - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select enroll")
        End Try
    End Sub
    Private Function Get_Assisdev_Connection() As OdbcConnection
        Try
            Assisdev_Connection.Open()
            Assisdev_Cmd = Assisdev_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Assisdev table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return Assisdev_Connection
    End Function
    Private Sub StartScheduleTransaction()
        Get_Schedule_Connection()
        Schedule_Trans = Schedule_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
        Schedule_Cmd.Transaction = Schedule_Trans
        Schedule_TransCommitted = False
    End Sub
    Private Sub Load_Schedule_Data()
        Dim tq As String

        If Schedule_TransCommitted Then
            StartScheduleTransaction()
        End If

        ' 0. objectiv.objno, 
        ' 1. schedule.progtitle, 
        ' 2. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle AS resfull, 
        ' 3. schedule.location, 
        ' 4. t_time, 
        ' 5. durationhr, 
        ' 6. durationmn, 
        ' 7. monday, 
        ' 8. tuesday, 
        ' 9. wednesday, 
        '10. thursday, 
        '11. friday, 
        '12. saturday, 
        '13. sunday, 
        '14. rmonday,
        '15. rtuesday, 
        '16. rwednesday, 
        '17. rthursday, 
        '18. rfriday, 
        '19. rsaturday, 
        '20. rsunday, 
        '21. recorddata, 
        '22. anytime, 
        '23. anyper, 
        '24. ranytime, 
        '25. ranyper, 
        '26. schedule.resp_key, 
        '27. schedule.obj_key,
        '28. sched_key 

        tq = "select objectiv.objno, schedule.progtitle, rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle AS resfull, schedule.location, t_time, durationhr, durationmn, monday, tuesday, wednesday, thursday, friday, saturday, sunday, "
        tq = tq + "rmonday,rtuesday, rwednesday, rthursday, rfriday, rsaturday, rsunday, recorddata, anytime, anyper, ranytime, ranyper, schedule.resp_key, schedule.obj_key, sched_key from schedule left outer join staff on "
        tq = tq + "schedule.resp_key = staff.staff_key left outer join objectiv on objectiv.obj_key = schedule.obj_key and objectiv.is_current=1 where schedule.client_key=" + openclikey.ToString.Trim + "order by t_time" '" order by cast(ttime as datetime)"
        Try
            Schedule_Cmd.CommandText = tq
            da_Schedule.SelectCommand = Schedule_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_Schedule)
            da_Schedule.Fill(ds_Schedule, "Schedule")
            Try
                da_Schedule.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                tq = "INSERT schedule (progtitle, location, t_time, durationhr, durationmn, monday, tuesday, wednesday, thursday, friday, saturday, sunday, rmonday,rtuesday, rwednesday, rthursday, rfriday, rsaturday, rsunday, recorddata, anytime, anyper, ranytime, ranyper, resp_key, obj_key,sched_key) values( ?,?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,?)"
                da_Schedule.InsertCommand = New OdbcCommand(tq, TeamMbr_Connection)
                ' 1. PROGTITLE, 
                da_Schedule.InsertCommand.Parameters.Add("@PROGTITLE", OdbcType.Char)
                da_Schedule.InsertCommand.Parameters(0).SourceColumn = "PROGTITLE"
                ' 3. LOCATION, 
                da_Schedule.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                da_Schedule.InsertCommand.Parameters(1).SourceColumn = "LOCATION"
                ' 4. T_TIME, 
                da_Schedule.InsertCommand.Parameters.Add("@T_TIME", OdbcType.DateTime)
                da_Schedule.InsertCommand.Parameters(2).SourceColumn = "T_TIME"
                ' 5. DURATIONHR, 
                da_Schedule.InsertCommand.Parameters.Add("@DURATIONHR", OdbcType.Int)
                da_Schedule.InsertCommand.Parameters(3).SourceColumn = "DURATIONHR"
                ' 6. DURATIONMN, 
                da_Schedule.InsertCommand.Parameters.Add("@DURATIONMN", OdbcType.Int)
                da_Schedule.InsertCommand.Parameters(4).SourceColumn = "DURATIONMN"
                ' 7. MONDAY, 
                da_Schedule.InsertCommand.Parameters.Add("@MONDAY", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(5).SourceColumn = "MONDAY"
                ' 8. TUESDAY, 
                da_Schedule.InsertCommand.Parameters.Add("@TUESDAY", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(6).SourceColumn = "TUESDAY"
                ' 9. WEDNESDAY, 
                da_Schedule.InsertCommand.Parameters.Add("@WEDNESDAY", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(7).SourceColumn = "WEDNESDAY"
                '10. THURSDAY, 
                da_Schedule.InsertCommand.Parameters.Add("@THURSDAY", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(8).SourceColumn = "THURSDAY"
                '11. FRIDAY, 
                da_Schedule.InsertCommand.Parameters.Add("@FRIDAY", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(9).SourceColumn = "FRIDAY"
                '12. SATURDAY, 
                da_Schedule.InsertCommand.Parameters.Add("@SATURDAY", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(10).SourceColumn = "SATURDAY"
                '13. SUNDAY, 
                da_Schedule.InsertCommand.Parameters.Add("@SUNDAY", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(11).SourceColumn = "SUNDAY"
                '14. RMONDAY,
                da_Schedule.InsertCommand.Parameters.Add("@RMONDAY", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(12).SourceColumn = "RMONDAY"
                '15. RTUESDAY, 
                da_Schedule.InsertCommand.Parameters.Add("@RTUESDAY", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(13).SourceColumn = "RTUESDAY"
                '16. RWEDNESDAY, 
                da_Schedule.InsertCommand.Parameters.Add("@RWEDNESDAY", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(14).SourceColumn = "RWEDNESDAY"
                '17. RTHURSDAY, 
                da_Schedule.InsertCommand.Parameters.Add("@RTHURSDAY", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(15).SourceColumn = "RTHURSDAY"
                '18. RFRIDAY, 
                da_Schedule.InsertCommand.Parameters.Add("@RFRIDAY", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(16).SourceColumn = "RFRIDAY"
                '19. RSATURDAY, 
                da_Schedule.InsertCommand.Parameters.Add("@RSATURDAY", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(17).SourceColumn = "RSATURDAY"
                '20. RSUNDAY, 
                da_Schedule.InsertCommand.Parameters.Add("@RSUNDAY", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(18).SourceColumn = "RSUNDAY"
                '21. RECORDDATA, 
                da_Schedule.InsertCommand.Parameters.Add("@RECORDDATA", OdbcType.Bit)
                da_Schedule.InsertCommand.Parameters(19).SourceColumn = "RECORDDATA"
                '22. ANYTIME, 
                da_Schedule.InsertCommand.Parameters.Add("@ANYTIME", OdbcType.Int)
                da_Schedule.InsertCommand.Parameters(20).SourceColumn = "ANYTIME"
                '23. ANYPER, 
                da_Schedule.InsertCommand.Parameters.Add("@ANYPER", OdbcType.Char)
                da_Schedule.InsertCommand.Parameters(21).SourceColumn = "ANYPER"
                '24. RANYTIME, 
                da_Schedule.InsertCommand.Parameters.Add("@RANYTIME", OdbcType.Int)
                da_Schedule.InsertCommand.Parameters(22).SourceColumn = "RANYTIME"
                '25. RANYPER, 
                da_Schedule.InsertCommand.Parameters.Add("@RANYPER", OdbcType.Char)
                da_Schedule.InsertCommand.Parameters(23).SourceColumn = "RANYPER"
                '26. RESP_KEY, 
                da_Schedule.InsertCommand.Parameters.Add("@TITLE", OdbcType.Int)
                da_Schedule.InsertCommand.Parameters(24).SourceColumn = "TITLE"
                '27. OBJ_KEY,
                da_Schedule.InsertCommand.Parameters.Add("@OBJ_KEY", OdbcType.Int)
                da_Schedule.InsertCommand.Parameters(25).SourceColumn = "OBJ_KEY"
                '28. SCHED_KEY 
                da_Schedule.InsertCommand.Parameters.Add("@SCHED_KEY", OdbcType.Int)
                da_Schedule.InsertCommand.Parameters(26).SourceColumn = "SCHED_KEY"
                da_Schedule.InsertCommand.Transaction = da_Schedule.SelectCommand.Transaction
            End Try
            Try
                da_Schedule.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                'Dim tq As String
                tq = "UPDATE SCHEDULE SET PROGTITLE=?, LOCATION=?, T_TIME=?, DURATIONHR=?, DURATIONMN=?, MONDAY=?, TUESDAY=?, WEDNESDAY=?, THURSDAY=?, FRIDAY=?, SATURDAY=?, SUNDAY=?, RMONDAY=?,RTUESDAY=?, RWEDNESDAY=?, RTHURSDAY=?, RFRIDAY=?, RSATURDAY=?, RSUNDAY=?, RECORDDATA=?, ANYTIME=?, ANYPER=?, RANYTIME=?, RANYPER=?, RESP_KEY=?, OBJ_KEY=? WHERE SCHED_KEY=?"
                da_Schedule.UpdateCommand = New OdbcCommand(tq, Schedule_Connection)
                ' 1. PROGTITLE, 
                da_Schedule.UpdateCommand.Parameters.Add("@PROGTITLE", OdbcType.Char)
                da_Schedule.UpdateCommand.Parameters(0).SourceColumn = "PROGTITLE"
                ' 3. LOCATION, 
                da_Schedule.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                da_Schedule.UpdateCommand.Parameters(1).SourceColumn = "LOCATION"
                ' 4. T_TIME, 
                da_Schedule.UpdateCommand.Parameters.Add("@T_TIME", OdbcType.DateTime)
                da_Schedule.UpdateCommand.Parameters(2).SourceColumn = "T_TIME"
                ' 5. DURATIONHR, 
                da_Schedule.UpdateCommand.Parameters.Add("@DURATIONHR", OdbcType.Int)
                da_Schedule.UpdateCommand.Parameters(3).SourceColumn = "DURATIONHR"
                ' 6. DURATIONMN, 
                da_Schedule.UpdateCommand.Parameters.Add("@DURATIONMN", OdbcType.Int)
                da_Schedule.UpdateCommand.Parameters(4).SourceColumn = "DURATIONMN"
                ' 7. MONDAY, 
                da_Schedule.UpdateCommand.Parameters.Add("@MONDAY", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(5).SourceColumn = "MONDAY"
                ' 8. TUESDAY, 
                da_Schedule.UpdateCommand.Parameters.Add("@TUESDAY", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(6).SourceColumn = "TUESDAY"
                ' 9. WEDNESDAY, 
                da_Schedule.UpdateCommand.Parameters.Add("@WEDNESDAY", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(7).SourceColumn = "WEDNESDAY"
                '10. THURSDAY, 
                da_Schedule.UpdateCommand.Parameters.Add("@THURSDAY", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(8).SourceColumn = "THURSDAY"
                '11. FRIDAY, 
                da_Schedule.UpdateCommand.Parameters.Add("@FRIDAY", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(9).SourceColumn = "FRIDAY"
                '12. SATURDAY, 
                da_Schedule.UpdateCommand.Parameters.Add("@SATURDAY", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(10).SourceColumn = "SATURDAY"
                '13. SUNDAY, 
                da_Schedule.UpdateCommand.Parameters.Add("@SUNDAY", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(11).SourceColumn = "SUNDAY"
                '14. RMONDAY,
                da_Schedule.UpdateCommand.Parameters.Add("@RMONDAY", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(12).SourceColumn = "RMONDAY"
                '15. RTUESDAY, 
                da_Schedule.UpdateCommand.Parameters.Add("@RTUESDAY", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(13).SourceColumn = "RTUESDAY"
                '16. RWEDNESDAY, 
                da_Schedule.UpdateCommand.Parameters.Add("@RWEDNESDAY", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(14).SourceColumn = "RWEDNESDAY"
                '17. RTHURSDAY, 
                da_Schedule.UpdateCommand.Parameters.Add("@RTHURSDAY", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(15).SourceColumn = "RTHURSDAY"
                '18. RFRIDAY, 
                da_Schedule.UpdateCommand.Parameters.Add("@RFRIDAY", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(16).SourceColumn = "RFRIDAY"
                '19. RSATURDAY, 
                da_Schedule.UpdateCommand.Parameters.Add("@RSATURDAY", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(17).SourceColumn = "RSATURDAY"
                '20. RSUNDAY, 
                da_Schedule.UpdateCommand.Parameters.Add("@RSUNDAY", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(18).SourceColumn = "RSUNDAY"
                '21. RECORDDATA, 
                da_Schedule.UpdateCommand.Parameters.Add("@RECORDDATA", OdbcType.Bit)
                da_Schedule.UpdateCommand.Parameters(19).SourceColumn = "RECORDDATA"
                '22. ANYTIME, 
                da_Schedule.UpdateCommand.Parameters.Add("@ANYTIME", OdbcType.Int)
                da_Schedule.UpdateCommand.Parameters(20).SourceColumn = "ANYTIME"
                '23. ANYPER, 
                da_Schedule.UpdateCommand.Parameters.Add("@ANYPER", OdbcType.Char)
                da_Schedule.UpdateCommand.Parameters(21).SourceColumn = "ANYPER"
                '24. RANYTIME, 
                da_Schedule.UpdateCommand.Parameters.Add("@RANYTIME", OdbcType.Int)
                da_Schedule.UpdateCommand.Parameters(22).SourceColumn = "RANYTIME"
                '25. RANYPER, 
                da_Schedule.UpdateCommand.Parameters.Add("@RANYPER", OdbcType.Char)
                da_Schedule.UpdateCommand.Parameters(23).SourceColumn = "RANYPER"
                '26. RESP_KEY, 
                da_Schedule.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Int)
                da_Schedule.UpdateCommand.Parameters(24).SourceColumn = "TITLE"
                '27. OBJ_KEY,
                da_Schedule.UpdateCommand.Parameters.Add("@OBJ_KEY", OdbcType.Int)
                da_Schedule.UpdateCommand.Parameters(25).SourceColumn = "OBJ_KEY"
                '28. SCHED_KEY 
                da_Schedule.UpdateCommand.Parameters.Add("@SCHED_KEY", OdbcType.Int)
                da_Schedule.UpdateCommand.Parameters(26).SourceColumn = "SCHED_KEY"
                da_Schedule.UpdateCommand.Transaction = da_Schedule.InsertCommand.Transaction
            End Try
            Try
                da_Schedule.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                da_Schedule.DeleteCommand = New OdbcCommand("DELETE Schedule WHERE Schedule_KEY = ?", Schedule_Connection)
                da_Schedule.DeleteCommand.Parameters.Add("@SCHED_KEY", OdbcType.Int)
                da_Schedule.DeleteCommand.Parameters(0).Value = "SCHED_KEY"
                da_Schedule.DeleteCommand.Transaction = da_Schedule.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            Try
                tq = "select objectiv.objno, schedule.progtitle, rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle AS resfull, schedule.location, t_time, durationhr, durationmn, monday, tuesday, wednesday, thursday, friday, saturday, sunday, "
                tq = tq + "rmonday,rtuesday, rwednesday, rthursday, rfriday, rsaturday, rsunday, recorddata, anytime, anyper, ranytime, ranyper, schedule.resp_key, schedule.obj_key, sched_key from schedule left outer join staff on "
                tq = tq + "schedule.resp_key = staff.staff_key left outer join objectiv on objectiv.obj_key = schedule.obj_key and objectiv.is_current=1 where schedule.client_key=" + openclikey.ToString.Trim
                ds_Schedule.Clear()
                Schedule_Cmd.CommandText = tq
                da_Schedule.SelectCommand = Schedule_Cmd
                Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_Schedule)
                da_Schedule.Fill(ds_Schedule, "Schedule")
                Try
                    da_Schedule.InsertCommand = cb.GetInsertCommand()
                Catch ex3 As Exception
                    MsgBox("Unable to create Insert command for Schedule", MsgBoxStyle.OkOnly)
                End Try
                Try
                    da_Schedule.UpdateCommand = cb.GetUpdateCommand()
                Catch ex3 As Exception
                    MsgBox("Unable to create Update Command for Schedule")
                    'Dim tq As String
                    'tq = "UPDATE ENROLL SET TITLE=?, PROVIDER=?, ENROLL_KEY=? "

                    'da_Schedule.UpdateCommand = New OdbcCommand(tq, Schedule_Connection)
                    ' 0. TITLE, 
                    'da_Schedule.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                    'da_Schedule.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                    ' 1. PROVIDER, 
                    'da_Schedule.UpdateCommand.Parameters.Add("@PROVIDER", OdbcType.Char)
                    'da_Schedule.UpdateCommand.Parameters(1).SourceColumn = "PROVIDER"
                    ' 2. START, 
                    'da_Schedule.UpdateCommand.Parameters.Add("@START", OdbcType.DateTime)
                    'da_Schedule.UpdateCommand.Parameters(2).SourceColumn = "START"
                    'da_Schedule.UpdateCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                    'da_Schedule.UpdateCommand.Parameters(16).SourceColumn = "ENROLL_KEY"
                    'da_Schedule.UpdateCommand.Transaction = da_Schedule.InsertCommand.Transaction

                End Try
                Try
                    da_Schedule.DeleteCommand = cb.GetDeleteCommand()
                Catch ex3 As Exception
                    MsgBox("Unable to create Delete Command for Schedule")
                    'da_Schedule.DeleteCommand = New OdbcCommand("DELETE Schedule WHERE Schedule_KEY = ?", Schedule_Connection)
                    'da_Schedule.DeleteCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                    'da_Schedule.DeleteCommand.Parameters(0).Value = "SERVOBJ_KEY"
                    'da_Schedule.DeleteCommand.Transaction = da_Schedule.InsertCommand.Transaction
                End Try
            Catch ex2 As Exception
                MsgBox("Error: Unable to access Schedule - " & ex2.Message & ": " & ex2.Source, MsgBoxStyle.OkOnly, "Select Schedule")
            End Try
        End Try
    End Sub
    Private Function Get_Schedule_Connection() As OdbcConnection
        Try
            Schedule_Connection.Open()
            Schedule_Cmd = Schedule_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Schedule table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return Schedule_Connection
    End Function

    Friend Sub ActionOnDataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        Freshen_Contacts_textboxes(ds_Contacts)

    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Friend Sub ActionOnDataGrid3_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        MsgBox("Missing Code cusBehaviorCliScres.ActionOnDataGrid3_currentCellChanged", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Programer Note")
    End Sub
    Friend Sub ActionOn_g3Insert_Click(ByVal sender As Object, ByVal e As System.EventArgs)
        MsgBox("Missing Code cusBehaviorCliScres.ActionOn_g3Insert_click", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Programer Note")
    End Sub
    Friend Sub ActionOn_g3OK_Click(ByVal sender As Object, ByVal e As System.EventArgs)
        MsgBox("Missing Code cusBehaviorCliScres.ActionOn_g3OK_click", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Programer Note")
    End Sub
    Friend Sub ActionOn_g3Cancel_Click(ByVal sender As Object, ByVal e As System.EventArgs)
        MsgBox("Missing Code cusBehaviorCliScres.ActionOn_g3Cancel_click", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Programer Note")
    End Sub
    Friend Sub ActionOn_g3Edit_Click(ByVal sender As Object, ByVal e As System.EventArgs)
        MsgBox("Missing Code cusBehaviorCliScres.ActionOn_g3Edit_click", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Programer Note")
    End Sub
    Friend Sub ActionOn_g3Delete_Click(ByVal sender As Object, ByVal e As System.EventArgs)
        MsgBox("Missing Code cusBehaviorCliScres.ActionOn_g3Delete_click", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Programer Note")
    End Sub
    Friend Sub ActionOnDataGrid4_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        MsgBox("Missing Code cusBehaviorCliScres.ActionOnDataGrid4_currentCellChanged", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Programer Note")
    End Sub
    Friend Sub ActionOnDataGrid5_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        MsgBox("Missing Code cusBehaviorCliScres.ActionOnDataGrid5_currentCellChanged", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Programer Note")
    End Sub
    Friend Sub ActionOnDataGrid6_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        MsgBox("Missing Code cusBehaviorCliScres.ActionOnDataGrid6_currentCellChanged", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Programer Note")
    End Sub
    Friend Sub ActionOnDataGrid7_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        MsgBox("Missing Code cusBehaviorCliScres.ActionOnDataGrid7_currentCellChanged", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Programer Note")
    End Sub

    Friend Sub ActionOnDataGrid2_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        Freshen_Supports_textboxes(dsSupports)

    End Sub 'ActionOnDataGrid2_CurrentCellChanged

    Friend Sub ActionOnCliScres_Activated(ByVal sender As Object, ByVal e As System.EventArgs)

        'If reactivating = False Then
        '    Dim z As Integer
        '    For z = 0 To TabControl1.Controls.Count
        '        If TabControl1.Controls.Item(z).Name = CliScresPage Then
        '            TabControl1.SelectedIndex = z
        '            Exit For
        '        End If
        '    Next
        'If CliScresPage = "KeyInfo" Then
        '    TabControl1.SelectedIndex = 0
        '    'KeyInfo.Focus()
        'ElseIf CliScresPage = "Health" Then
        '    TabControl1.SelectedIndex = 1
        '    'Health.Focus()
        'ElseIf CliScresPage = "Behavior" Then
        '    TabControl1.SelectedIndex = 2
        '    'Behavior.Focus()
        'ElseIf CliScresPage = "Skills" Then
        '    TabControl1.SelectedIndex = 3
        '    'Skills.Focus()
        'ElseIf CliScresPage = "SocialWrk" Then
        '    TabControl1.SelectedIndex = 4
        '    'SocialWrk.Focus()
        'ElseIf CliScresPage = "dsm4Diag" Then
        '    TabControl1.SelectedIndex = 5
        '    'dsm4Diag.Focus()
        'ElseIf CliScresPage = "IncFin" Then
        '    TabControl1.SelectedIndex = 6
        '    'IncFin.Focus()
        'ElseIf CliScresPage = "AcctAsset" Then
        '    TabControl1.SelectedIndex = 7
        '    'AcctAsset.Focus()
        'ElseIf CliScresPage = "Supports" Then

        '    TabControl1.SelectedIndex = 8
        '    'AcctAsset.Focus()
        'ElseIf CliScresPage = "Contacts" Then
        '    TabControl1.SelectedIndex = 8
        '    'AcctAsset.Focus()
        'ElseIf CliScresPage = "TeamMbrs" Then
        '    TabControl1.SelectedIndex = 10
        '    'AcctAsset.Focus()
        'ElseIf CliScresPage = "Meds" Then
        '    TabControl1.SelectedIndex = 11
        '    'AcctAsset.Focus()
        'ElseIf CliScresPage = "Sched" Then
        '    TabControl1.SelectedIndex = 12
        '    'AcctAsset.Focus()
        'ElseIf CliScresPage = "AssisDev" Then
        '    TabControl1.SelectedIndex = 13
        '    'AcctAsset.Focus()
        'Else
        '    TabControl1.SelectedIndex = 0
        '    'KeyInfo.Focus()
        'End If
        '    reactivating = True
        'End If

    End Sub 'ActionOnCliScres_Activated

    Friend Sub ActionOnCommand1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        'do form weighthist

    End Sub 'ActionOnCommand1_Click

    Friend Sub ActionOnButton3_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        MsgBox("GAF Assistant button pushed", MsgBoxStyle.OkOnly)
        'do form gaf

    End Sub 'ActionOnButton3_Click

    Friend Sub ActionOnButton4_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        MsgBox("SOFA Assistant button pushed", MsgBoxStyle.OkOnly)
        'do form sofa

    End Sub 'ActionOnButton4_Click

    Friend Sub ActionOnComboBox1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim insme As String = ""
        Dim ht(0) As String
        Dim h As String = ""
        Dim t As Boolean = False
        Dim a, b As Integer

        With oCliScres
            insme = Axis1(.ComboBox1.SelectedIndex, 1).trim + " " + Axis1(.ComboBox1.SelectedIndex, 0).trim
            a = 0
            t = True
            If insme.Trim <> "Select from Axis I" Then
                Do While t
                    Try
                        h = .HTextBox1.Text.Split(Chr(13) + Chr(10))(a)
                        ReDim Preserve ht(a)
                        ht(a) = h
                        a = a + 1
                    Catch ex As Exception
                        t = False
                        a = a - 1
                    End Try
                Loop
                t = True
                For b = 0 To a
                    If insme.Trim = ht(b).Trim Then
                        t = False
                        Exit For
                    End If
                Next
                If t Then
                    If "" = .HTextBox1.Text Then
                        .HTextBox1.Text = insme
                    Else
                        .HTextBox1.Text = .HTextBox1.Text + Chr(13) + Chr(10) + insme
                    End If
                End If
            End If
            .ComboBox1.SelectedIndex = 0
            'this.value=axis1[1,1]
        End With 'oCliScres

    End Sub 'ActionOnComboBox1_SelectedIndexChanged

    Friend Sub ActionOnComboBox2_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim insme As String = ""
        Dim ht(0) As String
        Dim h As String = ""
        Dim t As Boolean = False
        Dim a, b As Integer

        With oCliScres
            insme = Axis2(.ComboBox2.SelectedIndex, 1).trim + " " + Axis2(.ComboBox2.SelectedIndex, 0).trim
            a = 0
            t = True
            If insme.Trim <> "Select from Axis II" Then
                Do While t
                    Try
                        h = .HTextBox2.Text.Split(Chr(13) + Chr(10))(a)
                        ReDim Preserve ht(a)
                        ht(a) = h
                        a = a + 1
                    Catch ex As Exception
                        t = False
                        a = a - 1
                    End Try
                Loop
                t = True
                For b = 0 To a
                    If insme.Trim = ht(b).Trim Then
                        t = False
                        Exit For
                    End If
                Next
                If t Then
                    If "" = .HTextBox2.Text Then
                        .HTextBox2.Text = insme
                    Else
                        .HTextBox2.Text = .HTextBox2.Text + Chr(13) + Chr(10) + insme
                    End If
                End If
            End If
            .ComboBox2.SelectedIndex = 0
            'this.value=axis1[1,1]
        End With 'ActionOnComboBox2_SelectedIndexChanged
    End Sub 'ActionOnComboBox2_SelectedIndexChanged

    Friend Sub ActionOnComboBox3_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim insme As String = ""
        Dim ht(0) As String
        Dim h As String = ""
        Dim t As Boolean = False
        Dim a, b As Integer

        With oCliScres
            insme = Axis3(.ComboBox3.SelectedIndex, 1).trim + " " + Axis3(.ComboBox3.SelectedIndex, 0).trim
            a = 0
            t = True
            If insme.Trim <> "Select from Axis III" Then
                Do While t
                    Try
                        h = .HTextBox3.Text.Split(Chr(13) + Chr(10))(a)
                        ReDim Preserve ht(a)
                        ht(a) = h
                        a = a + 1
                    Catch ex As Exception
                        t = False
                        a = a - 1
                    End Try
                Loop
                t = True
                For b = 0 To a
                    If insme.Trim = ht(b).Trim Then
                        t = False
                        Exit For
                    End If
                Next
                If t Then
                    If "" = .HTextBox3.Text Then
                        .HTextBox3.Text = insme
                    Else
                        .HTextBox3.Text = .HTextBox3.Text + Chr(13) + Chr(10) + insme
                    End If
                End If
            End If
            .ComboBox3.SelectedIndex = 0
            'this.value=axis1[1,1]
        End With 'oCliScres
    End Sub 'ActionOnComboBox3_SelectedIndexChanged

    Friend Sub ActionOnComboBox4_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim insme As String = ""
        Dim ht(0) As String
        Dim h As String = ""
        Dim t As Boolean = False
        Dim a, b As Integer

        With oCliScres
            insme = Axis4(.ComboBox4.SelectedIndex).trim
            a = 0
            t = True
            If insme.Trim <> "Select from Axis IV" Then
                Do While t
                    Try
                        h = .HTextBox4.Text.Split(Chr(13) + Chr(10))(a)
                        ReDim Preserve ht(a)
                        ht(a) = h
                        a = a + 1
                    Catch ex As Exception
                        t = False
                        a = a - 1
                    End Try
                Loop
                t = True
                For b = 0 To a
                    If insme.Trim = ht(b).Trim Then
                        t = False
                        Exit For
                    End If
                Next
                If t Then
                    If "" = .HTextBox4.Text Then
                        .HTextBox4.Text = insme
                    Else
                        .HTextBox4.Text = .HTextBox4.Text + Chr(13) + Chr(10) + insme
                    End If
                End If
            End If
            .ComboBox4.SelectedIndex = 0
            'this.value=axis1[1,1]
        End With 'oCliScres
    End Sub 'ActionOnComboBox4_SelectedIndexChanged

    Friend Sub ActionOn_cliname_Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            TextToCheck = .cliname_Text1.Text
            ControlBeingChecked = .cliname_Text1
            .btnSpellChkr.Enabled = True
        End With 'oCliScres

    End Sub 'ActionOn_cliname_Text1_GotFocus

    Private Sub Contacts_Enabler(ByVal param As Boolean)

        With oCliScres
            .contact_Text.Enabled = param
            .fam_contacts_address_Text.Enabled = param
            .fam_contacts_address2_Text.Enabled = param
            .fam_contacts_city_Text.Enabled = param
            .fam_contacts_state_Combo.Enabled = param
            .fam_contacts_zip_Text.Enabled = param
            .fam_contacts_ssn_Text.Enabled = param
            .guardian_Check.Enabled = param
            .emergency_Check.Enabled = param
            .fam_contacts_hphone_Text.Enabled = param
            .fam_contacts_wphone_Text.Enabled = param
            .relation_Pickfly.Enabled = param
            .fam_contacts_dob_Text.Enabled = param
            .nextofkin_Check.Enabled = param
            .fam_contacts_pager_Text.Enabled = param
            .fam_contacts_cellphone_text.Enabled = param
            .fam_contacts_email_text.Enabled = param
            .contact_method_combo.Enabled = param
            .grdntype_combo.Enabled = param
            .DateTimePicker1.Enabled = param
            .selseq_Text.Enabled = param
            .guardiantypecode_text.Enabled = param
            .DateTimePicker2.Enabled = param
            .fam_contacts_notes_Edit.ReadOnly = Not param
            If param Then
                .fam_contacts_notes_Edit.BackColor = ActiveBackColor
                .fam_contacts_notes_Edit.ForeColor = ActiveForeColor
            Else
                .fam_contacts_notes_Edit.BackColor = DisabledBackColor
                .fam_contacts_notes_Edit.ForeColor = DisabledForeColor
            End If
        End With 'oCliScres

    End Sub
    Private Sub suppEnabler(ByVal param As Boolean)
        With oCliScres
            .title_Text.Enabled = param
            .subtitle_Text.Enabled = param
            .provider_Combo.Enabled = param
            .supp_start.Enabled = param
            .supp_endd.Enabled = param
            .ru_Combo.Enabled = param
            .progloc_Combo.Enabled = param
            .status_Combo.Enabled = param
            .progtype_Combo.Enabled = param
            .code1_contact_Text.Enabled = param
            .code2_phone_Text.Enabled = param
            .code3_othrinfo_Text.Enabled = param
            .supp_resp_Combo.Enabled = param
            .reascomp_Text.Enabled = param
            .supp_notes_Edit.ReadOnly = Not param
            If param Then
                .supp_notes_Edit.BackColor = ActiveBackColor
                .supp_notes_Edit.ForeColor = ActiveForeColor
            Else
                .supp_notes_Edit.BackColor = DisabledBackColor
                .supp_notes_Edit.ForeColor = DisabledForeColor
            End If

        End With 'oCliScres
    End Sub
    Friend Sub ActionOn_g2Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            InEdit = 0
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
            Try
                .BindingContext(dsSupports.Tables("Supports")).EndCurrentEdit()
                .BindingContext(dsSupports.Tables("Supports")).Position = .BindingContext(dsSupports.Tables("Supports")).Count - 1
                .BindingContext(dsSupports.Tables("Supports")).AddNew()
                .BindingContext(dsSupports.Tables("Supports")).Position = .BindingContext(dsSupports.Tables("Supports")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsSupports.Tables(0)).Position
                dsSupports.Tables(0).Rows(NewRowDex)(0) = "" ' 0. title, 
                dsSupports.Tables(0).Rows(NewRowDex)(1) = "" ' 1. provider, 
                dsSupports.Tables(0).Rows(NewRowDex)(2) = Now ' 2. start, 
                dsSupports.Tables(0).Rows(NewRowDex)(3) = DateAdd(DateInterval.Year, 1, Now) ' 3. endd, 
                dsSupports.Tables(0).Rows(NewRowDex)(4) = "" ' 4. ru, 
                dsSupports.Tables(0).Rows(NewRowDex)(5) = "" ' 5. progloc, 
                dsSupports.Tables(0).Rows(NewRowDex)(6) = "" ' 6. reascomp, 
                dsSupports.Tables(0).Rows(NewRowDex)(7) = "" ' 7. status, 
                dsSupports.Tables(0).Rows(NewRowDex)(8) = "" ' 8. progtype, 
                dsSupports.Tables(0).Rows(NewRowDex)(9) = "" ' 9. code1, 
                dsSupports.Tables(0).Rows(NewRowDex)(10) = "" '10. code2, 
                dsSupports.Tables(0).Rows(NewRowDex)(11) = "" '11. code3, 
                dsSupports.Tables(0).Rows(NewRowDex)(12) = "" '12. notes, 
                dsSupports.Tables(0).Rows(NewRowDex)(13) = userstafky '13. enroll.resp_key, 
                dsSupports.Tables(0).Rows(NewRowDex)(14) = userlast.Trim + "," + userfirst.Trim + " " + usermiddle.Trim '14. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,
                dsSupports.Tables(0).Rows(NewRowDex)(15) = openclikey
                dsSupports.Tables(0).Rows(NewRowDex)(16) = ""
                dsSupports.Tables(0).Rows(NewRowDex)(17) = -1 '15. enroll_key 

                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsSupports.Tables("Supports")).Count - 1
                .GSel2.DataGrid.Refresh()
                .Refresh()
                dsSupports.Tables("Supports").Rows(.GSel2.DataGrid.CurrentRowIndex)(dsSupports.Tables(0).Columns.Count - 1) = GetaKey("Enroll")
            Catch ex As Exception

            End Try
            suppEnabler(True)
            .title_Text.Focus()
            .GSel2.gDelete.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oCliScres

    End Sub 'ActionOn_g2Insert_Click

    Friend Sub ActionOn_g2OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            If "" <> dsSupports.Tables("Supports").Rows(.GSel2.DataGrid.CurrentRowIndex)(0).trim _
            And "" <> dsSupports.Tables("Supports").Rows(.GSel2.DataGrid.CurrentRowIndex)(1).trim Then
                dsSupports.Tables("Supports").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                daSupports.Update(dsSupports.Tables("Supports"))
                .GSel2.gInsert.Text = "Insert"
                suppEnabler(False)
                .GSel2.gDelete.Visible = True
                .GSel2.gInsert.Visible = True
                .GSel2.gEdit.Visible = True
                .GSel2.gInsert.Enabled = permitted("Enroll", "Insert")
                .GSel2.gEdit.Enabled = permitted("Enroll", "Update")
                .GSel2.gDelete.Enabled = permitted("Enroll", "Delete")
                .GSel2.gOK.Visible = False
                .GSel2.gCancel.Visible = False
                InEdit = 1
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("The Support Title and Provider fields must be filled out" + Chr(13) + "in order to insert this record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    'TODO Reinstate the following command
                    '.GSel2.gCancel_Click(sender, e)
                End If
            End If
        End With 'oCliScres

    End Sub 'ActionOn_g2OK_Click

    Friend Sub ActionOn_g2Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .BindingContext(dsSupports.Tables("Supports")).CancelCurrentEdit()
            dsSupports.Tables("Supports").Rows(.GSel2.DataGrid.CurrentRowIndex).RejectChanges()
            If InEdit Then
                dsSupports.Tables("Supports").Rows(.GSel2.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsSupports.Tables("Supports")).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            .GSel2.gDelete.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gInsert.Enabled = permitted("Enroll", "Insert")
            .GSel2.gEdit.Enabled = permitted("Enroll", "Update")
            .GSel2.gDelete.Enabled = permitted("Enroll", "Delete")
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
        End With 'oCliScres

        InEdit = 0
        suppEnabler(False)

    End Sub 'ActionOn_g2Cancel_Click

    Friend Sub ActionOn_g2Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            dsSupports.Tables("Supports").Rows(.GSel2.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = True
            .GSel2.gDelete.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oCliScres

        InEdit = 1
        suppEnabler(True)

    End Sub 'ActionOn_g2Edit_Click

    Friend Sub ActionOn_g2Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .BindingContext(dsSupports.Tables("Supports")).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            dsSupports.Tables("Supports").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
            daSupports.Update(dsSupports.Tables("Supports"))
        End With 'oCliScres

    End Sub 'ActionOn_g2Delete_Click

    'Private Sub title_Text_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) 'Handles title_Text.Validating
    '    If Me.title_Text.Text.Length > 40 Then
    '        'Me.title_Text.Invalidate()
    '        MsgBox("You have exceeded the character limit for this field which is 40 characters.  Please shorten your input", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Input value to long")
    '        Me.title_Text.Focus()
    '    End If
    'End Sub

    'Private Sub subtitle_Text_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) 'Handles subtitle_Text.Validating
    '    If Me.subtitle_Text.Text.Length > 40 Then
    '        'Me.title_Text.Invalidate()
    '        MsgBox("You have exceeded the character limit for this field which is 40 characters.  Please shorten your input", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Input value to long")
    '        Me.subtitle_Text.Focus()
    '    End If

    'End Sub

    Friend Sub ActionOnProvider_Combo_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        If oCliScres.provider_Combo.Text.Length > 35 Then
            'Me.title_Text.Invalidate()
            MsgBox("You have exceeded the character limit for this field which is 35 characters.  Please shorten your input", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Input value to long")
            oCliScres.provider_Combo.Focus()
        End If

    End Sub 'ActionOnProvider_Combo_Validating

    Friend Sub ActionOn_ru_Combo_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        If oCliScres.ru_Combo.Text.Length > 20 Then
            'Me.title_Text.Invalidate()
            MsgBox("You have exceeded the character limit for this field which is 20 characters.  Please shorten your input", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Input value to long")
            oCliScres.ru_Combo.Focus()
        End If

    End Sub 'ActionOn_ru_Combo_Validating

    Friend Sub ActionOnProgloc_Combo_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        If oCliScres.progloc_Combo.Text.Length > 30 Then
            'Me.title_Text.Invalidate()
            MsgBox("You have exceeded the character limit for this field which is 30 characters.  Please shorten your input", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Input value to long")
            oCliScres.progloc_Combo.Focus()
        End If

    End Sub 'ActionOnProgloc_Combo_Validating


    'Private Sub reascomp_Text_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) 'Handles reascomp_Text.Validating
    '    If Me.reascomp_Text.Text.Length > 15 Then
    '        'Me.title_Text.Invalidate()
    '        MsgBox("You have exceeded the character limit for this field which is 15 characters.  Please shorten your input", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Input value to long")
    '        Me.reascomp_Text.Focus()
    '    End If

    'End Sub

    Friend Sub ActionOnStatus_Combo_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        If oCliScres.status_Combo.Text.Length > 8 Then
            'Me.title_Text.Invalidate()
            MsgBox("You have exceeded the character limit for this field which is 8 characters.  Please shorten your input", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Input value to long")
            oCliScres.status_Combo.Focus()
        End If

    End Sub 'ActionOnStatus_Combo_Validating


    Friend Sub ActionOnProgtype_Combo_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)

        If oCliScres.progtype_Combo.Text.Length > 3 Then
            'Me.title_Text.Invalidate()
            MsgBox("You have exceeded the character limit for this field which is 3 characters.  Please shorten your input", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Input value to long")
            oCliScres.progtype_Combo.Focus()
        End If

    End Sub 'ActionOnProgtype_Combo_Validating

    'Private Sub code1_contact_Text_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) 'Handles code1_contact_Text.Validating
    '    If Me.code1_contact_Text.Text.Length > 24 Then
    '        'Me.title_Text.Invalidate()
    '        MsgBox("You have exceeded the character limit for this field which is 24 characters.  Please shorten your input", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Input value to long")
    '        Me.code1_contact_Text.Focus()
    '    End If

    'End Sub

    'Private Sub code2_phone_Text_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) 'Handles code2_phone_Text.Validating
    '    If Me.code2_phone_Text.Text.Length > 15 Then
    '        'Me.title_Text.Invalidate()
    '        MsgBox("You have exceeded the character limit for this field which is 15 characters.  Please shorten your input", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Input value to long")
    '        Me.code2_phone_Text.Focus()
    '    End If

    'End Sub

    'Private Sub code3_othrinfo_Text_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) 'Handles code3_othrinfo_Text.TextChanged

    'End Sub


    Friend Sub ActionOn_g1Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOptions.Visible = False
            .GSel1.gCustom.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            Try
                .BindingContext(ds_Contacts.Tables(0)).EndCurrentEdit()
                .BindingContext(ds_Contacts.Tables(0)).Position = .BindingContext(ds_Contacts.Tables(0)).Count - 1
                .BindingContext(ds_Contacts.Tables(0)).AddNew()
                .BindingContext(ds_Contacts.Tables(0)).Position = .BindingContext(ds_Contacts.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(ds_Contacts.Tables(0)).Position
                Dim z As Integer
                For z = 0 To ds_Contacts.Tables(0).Columns.Count - 1
                    If ds_Contacts.Tables(0).Columns(z).DataType.Name = "String" Then
                        ds_Contacts.Tables(0).Rows(NewRowDex)(z) = ""
                    ElseIf ds_Contacts.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                           ds_Contacts.Tables(0).Columns(z).DataType.Name = "Double" Or _
                           ds_Contacts.Tables(0).Columns(z).DataType.Name = "Single" Then
                        ds_Contacts.Tables(0).Rows(NewRowDex)(z) = 0
                    ElseIf ds_Contacts.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                        ds_Contacts.Tables(0).Rows(NewRowDex)(z) = False
                    ElseIf ds_Contacts.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                        ds_Contacts.Tables(0).Rows(NewRowDex)(z) = #1/1/1900#
                    Else
                        MsgBox("Unhandled datatype in Gsel Insert:  " + ds_Contacts.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to DataGrid1 Insert")
                    End If
                Next
                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(ds_Contacts.Tables(0)).Count - 1
                .GSel1.DataGrid.Refresh()
                Contacts_Enabler(True)
            Catch ex As Exception
                'No Action Taken
            End Try
        End With 'oCliScres

    End Sub 'ActionOn_g1Insert_Click

    Friend Sub ActionOn_g1Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel1.DataGrid.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oCliScres

    End Sub 'ActionOn_g1Edit_Click

    Friend Sub ActionOn_g1Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .BindingContext(ds_Contacts.Tables(0)).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            da_Contacts.Update(ds_Contacts.Tables(0))
        End With 'oCliScres

    End Sub 'ActionOn_g1Delete_Click

    Friend Sub ActionOn_g1OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            da_Contacts.Update(ds_Contacts.Tables(0))
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gCustom.Visible = .GSel1.HasCustom
            .GSel1.gOptions.Visible = .GSel1.HasOptions
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            .GSel1.gInsert.Enabled = permitted("Contacts", "Insert")
            .GSel1.gEdit.Enabled = permitted("Contacts", "Update")
            .GSel1.gDelete.Enabled = permitted("Contacts", "Delete")
        End With 'oCliScres

        Contacts_Enabler(False)

    End Sub 'ActionOn_g1OK_Click

    Friend Sub ActionOn_g1Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .BindingContext(ds_Contacts.Tables(0)).CancelCurrentEdit()
            ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            If InEdit Then
                ds_Contacts.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(ds_Contacts.Tables(0)).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gDelete.Enabled = permitted("Contacts", "Insert")
            .GSel1.gInsert.Enabled = permitted("Contacts", "Insert")
            .GSel1.gEdit.Enabled = permitted("Contacts", "Insert")
            .GSel1.gCustom.Visible = .GSel1.HasCustom
            .GSel1.gOptions.Visible = .GSel1.HasOptions
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
        End With 'oCliScres

        Contacts_Enabler(False)

    End Sub 'ActionOn_g1Cancel_Click
    Friend Sub ActionOn_g4_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .GSel4.gDelete.Visible = False
            .GSel4.gInsert.Visible = False
            .GSel4.gEdit.Visible = False
            .GSel4.gOptions.Visible = False
            .GSel4.gCustom.Visible = False
            .GSel4.gOK.Visible = True
            .GSel4.gCancel.Visible = True
            .GSel4.DataGrid.ReadOnly = False
            .GSel4.DataGrid.AllowNavigation = True
            .GSel4.DataGrid.Enabled = True
            Try
                .BindingContext(ds_TeamMbr.Tables(0)).EndCurrentEdit()
                .BindingContext(ds_TeamMbr.Tables(0)).Position = .BindingContext(ds_TeamMbr.Tables(0)).Count - 1
                .BindingContext(ds_TeamMbr.Tables(0)).AddNew()
                .BindingContext(ds_TeamMbr.Tables(0)).Position = .BindingContext(ds_TeamMbr.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(ds_TeamMbr.Tables(0)).Position
                Dim z As Integer
                For z = 0 To ds_TeamMbr.Tables(0).Columns.Count - 1
                    If ds_TeamMbr.Tables(0).Columns(z).DataType.Name = "String" Then
                        ds_TeamMbr.Tables(0).Rows(NewRowDex)(z) = ""
                    ElseIf ds_TeamMbr.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                           ds_TeamMbr.Tables(0).Columns(z).DataType.Name = "Double" Or _
                           ds_TeamMbr.Tables(0).Columns(z).DataType.Name = "Single" Then
                        ds_TeamMbr.Tables(0).Rows(NewRowDex)(z) = 0
                    ElseIf ds_TeamMbr.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                        ds_TeamMbr.Tables(0).Rows(NewRowDex)(z) = False
                    ElseIf ds_TeamMbr.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                        ds_TeamMbr.Tables(0).Rows(NewRowDex)(z) = #1/1/1900#
                    Else
                        MsgBox("Unhandled datatype in Gsel Insert:  " + ds_TeamMbr.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to DataGrid4 Insert")
                    End If
                Next
                ds_TeamMbr.Tables(0).Rows(NewRowDex)(13) = userstafky '13. teammemb.staff_key,
                '14. teammemb.contac_key,
                '15. teammemb.team_key 
                .GSel4.DataGrid.CurrentRowIndex = .BindingContext(ds_TeamMbr.Tables(0)).Count - 1
                .GSel4.DataGrid.Refresh()
                ds_TeamMbr.Tables(0).Rows(.GSel4.DataGrid.CurrentRowIndex)(ds_TeamMbr.Tables(0).Columns.Count - 1) = GetaKey("teammemb")
                Dim AddTeamMembForm As New AddTeamMemb
                AddTeamMembForm.ShowDialog()

                TeamMbr_Enabler(True)
            Catch ex As Exception
                Dim tt As String = ""
            End Try
        End With 'oCliScres

    End Sub 'ActionOn_g4_Insert_Click

    Friend Sub ActionOn_g4_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            ds_TeamMbr.Tables(0).Rows(.GSel4.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel4.DataGrid.ReadOnly = False
            .GSel4.DataGrid.AllowNavigation = False
            .GSel4.DataGrid.Enabled = True
            .GSel4.DataGrid.Enabled = False
            .GSel4.gDelete.Visible = False
            .GSel4.gInsert.Visible = False
            .GSel4.gEdit.Visible = False
            .GSel4.gCustom.Visible = False
            .GSel4.gOptions.Visible = False
            .GSel4.gOK.Visible = True
            .GSel4.gCancel.Visible = True
        End With 'oCliScres

        TeamMbr_Enabler(True)

    End Sub 'ActionOn_g4_Edit_Click

    Friend Sub ActionOn_g4_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .BindingContext(ds_TeamMbr.Tables(0)).RemoveAt(.GSel4.DataGrid.CurrentRowIndex)
            ds_TeamMbr.Tables(0).Rows(.GSel4.DataGrid.CurrentRowIndex).EndEdit()
            da_TeamMbr.Update(ds_TeamMbr.Tables(0))
        End With 'oCliScres

    End Sub 'ActionOn_g4_Delete_Click

    Friend Sub ActionOn_g4_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            ds_TeamMbr.Tables(0).Rows(.GSel4.DataGrid.CurrentRowIndex).EndEdit()
            da_TeamMbr.Update(ds_TeamMbr.Tables("TeamMbr"))
            .GSel4.gDelete.Visible = True
            .GSel4.gInsert.Visible = True
            .GSel4.gEdit.Visible = True
            .GSel4.gCustom.Visible = .GSel4.HasCustom
            .GSel4.gOptions.Visible = .GSel4.HasOptions
            .GSel4.gOK.Visible = False
            .GSel4.gCancel.Visible = False
            .GSel4.gInsert.Enabled = permitted("teammemb", "Insert")
            .GSel4.gEdit.Enabled = permitted("teammemb", "Update")
            .GSel4.gDelete.Enabled = permitted("teammemb", "Delete")
        End With 'oCliScres

        TeamMbr_Enabler(False)

    End Sub 'ActionOn_g4_OK_Click

    Friend Sub ActionOn_g4_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .BindingContext(ds_TeamMbr.Tables(0)).CancelCurrentEdit()
            ds_TeamMbr.Tables(0).Rows(.GSel4.DataGrid.CurrentRowIndex).RejectChanges()
            If InEdit Then
                ds_TeamMbr.Tables(0).Rows(.GSel4.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(ds_TeamMbr.Tables(0)).RemoveAt(.GSel4.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel4.DataGrid.DataSource, .GSel4.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel4.DataGrid.Refresh()
            .GSel4.gDelete.Visible = True
            .GSel4.gInsert.Visible = True
            .GSel4.gEdit.Visible = True
            .GSel4.gDelete.Enabled = permitted("teammemb", "Insert")
            .GSel4.gInsert.Enabled = permitted("teammemb", "Insert")
            .GSel4.gEdit.Enabled = permitted("teammemb", "Insert")
            .GSel4.gCustom.Visible = .GSel4.HasCustom
            .GSel4.gOptions.Visible = .GSel4.HasOptions
            .GSel4.gOK.Visible = False
            .GSel4.gCancel.Visible = False
        End With 'oCliScres

        TeamMbr_Enabler(False)

    End Sub 'ActionOn_g4_Cancel_Click
    Private Sub TeamMbr_Enabler(ByVal param As Boolean)
        With oCliScres
            .tmbr_role_Text.Enabled = param
            .tmbr_address_Text.Enabled = param
            .tmbr_address2_Text.Enabled = param
            .tmbr_city_Text.Enabled = param
            .tmbr_state_combo.Enabled = param
            .tmbr_zip_Text.Enabled = param
            .isp_Check1.Enabled = param
            .tmbr_phone_Text.Enabled = param
        End With
    End Sub
    Private Sub Meds_Enabler(ByVal param As Boolean)

        With oCliScres
            .medicine_Combo.Enabled = param
            .med_start.Enabled = param
            .med_endd.Enabled = param
            .med_freq_Combo.Enabled = param
            .route_Combo.Enabled = param
            .dosage_Combo.Enabled = param
            .md_Text.Enabled = param
            .psych_Check.Enabled = param
            .mdphone_Text.Enabled = param
            .mdfax_Text.Enabled = param
            .precount_Text.Enabled = param
            .lastcount_Text.Enabled = param
            .count_date.Enabled = param
            .generic_Combo.Enabled = param
            .timeday_Text.Enabled = param
            .antidepres_check.Enabled = param
            .reason4_Edit.ReadOnly = Not param
            .seffects_Edit.ReadOnly = Not param
            .med_notes_Edit.ReadOnly = Not param
            If param Then
                .reason4_Edit.BackColor = ActiveBackColor
                .reason4_Edit.ForeColor = ActiveForeColor
                .seffects_Edit.BackColor = ActiveBackColor
                .seffects_Edit.ForeColor = ActiveForeColor
                .med_notes_Edit.BackColor = ActiveBackColor
                .med_notes_Edit.ForeColor = ActiveForeColor
            Else
                .reason4_Edit.BackColor = DisabledBackColor
                .reason4_Edit.ForeColor = DisabledForeColor
                .seffects_Edit.BackColor = DisabledBackColor
                .seffects_Edit.ForeColor = DisabledForeColor
                .med_notes_Edit.BackColor = DisabledBackColor
                .med_notes_Edit.ForeColor = DisabledForeColor
            End If
        End With 'oCliScres

    End Sub
    Private Sub Assisdev_Enabler(ByVal param As Boolean)

        With oCliScres
            .devicetype_Text.Enabled = param
            .domain_Combo.Enabled = param
            .namenumber_Text.Enabled = param
            .replacelife_Text.Enabled = param
            .maintype_Text.Enabled = param
            .maintsched_Text.Enabled = param
            .Combo3.Enabled = param
            .how2get1_Edit.ReadOnly = Not param
            If param Then
                .how2get1_Edit.BackColor = ActiveBackColor
                .how2get1_Edit.ForeColor = ActiveForeColor
            Else
                .how2get1_Edit.BackColor = DisabledBackColor
                .how2get1_Edit.ForeColor = DisabledForeColor
            End If
        End With 'oCliScres

    End Sub
    Private Sub Schedule_Enabler(ByVal param As Boolean)

        With oCliScres
            .objno_Combo.Enabled = param
            .progtitle_Text.Enabled = param
            .resp_Combo.Enabled = param
            .locat_Combo.Enabled = param
            .time_Text.Enabled = param
            .sched_Spinner1.Enabled = param
            .sched_Spinner2.Enabled = param
            .mon_CheckBox1.Enabled = param
            .tues_CheckBox2.Enabled = param
            .wed_CheckBox3.Enabled = param
            .thur_checkbox4.Enabled = param
            .fri_CheckBox5.Enabled = param
            .sat_CheckBox6.Enabled = param
            .sun_CheckBox7.Enabled = param
            .rmon_CheckBox8.Enabled = param
            .rtues_CheckBox9.Enabled = param
            .rwed_CheckBox10.Enabled = param
            .rthur_CheckBox11.Enabled = param
            .rfri_CheckBox12.Enabled = param
            .rsat_CheckBox13.Enabled = param
            .rsun_CheckBox14.Enabled = param
            .do_Text.Enabled = param
            .do_Combo.Enabled = param
            .record_Text.Enabled = param
            .record_Combo.Enabled = param
        End With 'oCliScres

    End Sub
    Friend Sub ActionOn_g5_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .GSel5.gDelete.Visible = False
            .GSel5.gInsert.Visible = False
            .GSel5.gEdit.Visible = False
            .GSel5.gOptions.Visible = False
            .GSel5.gCustom.Visible = False
            .GSel5.gOK.Visible = True
            .GSel5.gCancel.Visible = True
            .GSel5.DataGrid.ReadOnly = False
            .GSel5.DataGrid.AllowNavigation = True
            .GSel5.DataGrid.Enabled = True
            Try
                .BindingContext(ds_Meds.Tables(0)).EndCurrentEdit()
                .BindingContext(ds_Meds.Tables(0)).Position = .BindingContext(ds_Meds.Tables(0)).Count - 1
                .BindingContext(ds_Meds.Tables(0)).AddNew()
                .BindingContext(ds_Meds.Tables(0)).Position = .BindingContext(ds_Meds.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(ds_Meds.Tables(0)).Position
                Dim z As Integer
                For z = 0 To ds_Meds.Tables(0).Columns.Count - 1
                    If ds_Meds.Tables(0).Columns(z).DataType.Name = "String" Then
                        ds_Meds.Tables(0).Rows(NewRowDex)(z) = ""
                    ElseIf ds_Meds.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                           ds_Meds.Tables(0).Columns(z).DataType.Name = "Double" Or _
                           ds_Meds.Tables(0).Columns(z).DataType.Name = "Single" Then
                        ds_Meds.Tables(0).Rows(NewRowDex)(z) = 0
                    ElseIf ds_Meds.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                        ds_Meds.Tables(0).Rows(NewRowDex)(z) = False
                    ElseIf ds_Meds.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                        ds_Meds.Tables(0).Rows(NewRowDex)(z) = #1/1/1900#
                    Else
                        MsgBox("Unhandled datatype in Gsel Insert:  " + ds_Meds.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to DataGrid5 Insert")
                    End If
                Next
                .GSel5.DataGrid.CurrentRowIndex = .BindingContext(ds_Meds.Tables(0)).Count - 1
                .GSel5.DataGrid.Refresh()
                ' 0. medicine,
                ' 1. start,
                ' 2. endd,
                ' 3. freq,
                ' 4. route,
                ' 5. dosage,
                ' 6. mdprescrib,
                ' 7. psychotrop,
                ' 8. mdphone,
                ' 9. mdfax,
                '10. precount,
                '11. lastcount,
                '12. countdate,
                '13. generic,
                '14. timeday,
                '15. reason4,
                '16. seffects,
                '17. notes,
                '18. antidepress,
                '19. client_key,
                '20. meds_key 
                ds_Meds.Tables("Meds").Rows(.GSel5.DataGrid.CurrentRowIndex)(19) = openclikey
                ds_Meds.Tables("Meds").Rows(.GSel5.DataGrid.CurrentRowIndex)(ds_Meds.Tables(0).Columns.Count - 1) = GetaKey("Meds")
                Meds_Enabler(True)
            Catch ex As Exception
                'No Action Taken
            End Try
        End With 'oCliScres

    End Sub 'ActionOn_g5_Insert_Click

    Friend Sub ActionOn_g5_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            ds_Meds.Tables(0).Rows(.GSel5.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel5.DataGrid.ReadOnly = False
            .GSel5.DataGrid.AllowNavigation = False
            .GSel5.DataGrid.Enabled = True
            .GSel5.DataGrid.Enabled = False
            .GSel5.gDelete.Visible = False
            .GSel5.gInsert.Visible = False
            .GSel5.gEdit.Visible = False
            .GSel5.gCustom.Visible = False
            .GSel5.gOptions.Visible = False
            .GSel5.gOK.Visible = True
            .GSel5.gCancel.Visible = True
        End With 'oCliScres

        Meds_Enabler(True)

    End Sub 'ActionOn_g5_Edit_Click

    Friend Sub ActionOn_g5_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .BindingContext(ds_Meds.Tables(0)).RemoveAt(.GSel5.DataGrid.CurrentRowIndex)
            ds_Meds.Tables(0).Rows(.GSel5.DataGrid.CurrentRowIndex).EndEdit()
            da_Meds.Update(ds_Meds.Tables(0))
        End With 'oCliScres

    End Sub 'ActionOn_g5_Delete_Click

    Friend Sub ActionOn_g5_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            ds_Meds.Tables(0).Rows(.GSel5.DataGrid.CurrentRowIndex).EndEdit()
            da_Meds.Update(ds_Meds.Tables(0))
            .GSel5.gDelete.Visible = True
            .GSel5.gInsert.Visible = True
            .GSel5.gEdit.Visible = True
            .GSel5.gCustom.Visible = .GSel5.HasCustom
            .GSel5.gOptions.Visible = .GSel5.HasOptions
            .GSel5.gOK.Visible = False
            .GSel5.gCancel.Visible = False
            .GSel5.gInsert.Enabled = permitted("Meds", "Insert")
            .GSel5.gEdit.Enabled = permitted("Meds", "Update")
            .GSel5.gDelete.Enabled = permitted("Meds", "Delete")
        End With 'oCliScres

        Meds_Enabler(False)

    End Sub 'ActionOn_g5_OK_Click

    Friend Sub ActionOn_g5_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .BindingContext(ds_Meds.Tables(0)).CancelCurrentEdit()
            ds_Meds.Tables(0).Rows(.GSel5.DataGrid.CurrentRowIndex).RejectChanges()
            If InEdit Then
                ds_Meds.Tables(0).Rows(.GSel5.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(ds_Meds.Tables(0)).RemoveAt(.GSel5.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel5.DataGrid.DataSource, .GSel5.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel5.DataGrid.Refresh()
            .GSel5.gDelete.Visible = True
            .GSel5.gInsert.Visible = True
            .GSel5.gEdit.Visible = True
            .GSel5.gDelete.Enabled = permitted("Meds", "Insert")
            .GSel5.gInsert.Enabled = permitted("Meds", "Insert")
            .GSel5.gEdit.Enabled = permitted("Meds", "Insert")
            .GSel5.gCustom.Visible = .GSel5.HasCustom
            .GSel5.gOptions.Visible = .GSel5.HasOptions
            .GSel5.gOK.Visible = False
            .GSel5.gCancel.Visible = False
        End With 'oCliScres

        Meds_Enabler(False)

    End Sub 'ActionOn_g5_Cancel_Click

    Friend Sub ActionOn_g6_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .GSel6.gDelete.Visible = False
            .GSel6.gInsert.Visible = False
            .GSel6.gEdit.Visible = False
            .GSel6.gOptions.Visible = False
            .GSel6.gCustom.Visible = False
            .GSel6.gOK.Visible = True
            .GSel6.gCancel.Visible = True
            .GSel6.DataGrid.ReadOnly = False
            .GSel6.DataGrid.AllowNavigation = True
            .GSel6.DataGrid.Enabled = True
            Try
                .BindingContext(ds_Assisdev.Tables(0)).EndCurrentEdit()
                .BindingContext(ds_Assisdev.Tables(0)).Position = .BindingContext(ds_Assisdev.Tables(0)).Count - 1
                .BindingContext(ds_Assisdev.Tables(0)).AddNew()
                .BindingContext(ds_Assisdev.Tables(0)).Position = .BindingContext(ds_Assisdev.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(ds_Assisdev.Tables(0)).Position
                Dim z As Integer
                For z = 0 To ds_Assisdev.Tables(0).Columns.Count - 1
                    If ds_Assisdev.Tables(0).Columns(z).DataType.Name = "String" Then
                        ds_Assisdev.Tables(0).Rows(NewRowDex)(z) = ""
                    ElseIf ds_Assisdev.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                           ds_Assisdev.Tables(0).Columns(z).DataType.Name = "Double" Or _
                           ds_Assisdev.Tables(0).Columns(z).DataType.Name = "Single" Then
                        ds_Assisdev.Tables(0).Rows(NewRowDex)(z) = 0
                    ElseIf ds_Assisdev.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                        ds_Assisdev.Tables(0).Rows(NewRowDex)(z) = False
                    ElseIf ds_Assisdev.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                        ds_Assisdev.Tables(0).Rows(NewRowDex)(z) = #1/1/1900#
                    Else
                        MsgBox("Unhandled datatype in Gsel Insert:  " + ds_Assisdev.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to DataGrid6 Insert")
                    End If
                Next
                .GSel6.DataGrid.CurrentRowIndex = .BindingContext(ds_Assisdev.Tables(0)).Count - 1
                .GSel6.DataGrid.Refresh()
                ds_Assisdev.Tables("Assisdev").Rows(.GSel6.DataGrid.CurrentRowIndex)(ds_Assisdev.Tables(0).Columns.Count - 1) = GetaKey("Assisdev")
                Assisdev_Enabler(True)
            Catch ex As Exception
                'No Action Taken
            End Try
        End With 'oCliScres

    End Sub 'ActionOn_g6_Insert_Click

    Friend Sub ActionOn_g6_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            ds_Assisdev.Tables(0).Rows(.GSel6.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel6.DataGrid.ReadOnly = False
            .GSel6.DataGrid.AllowNavigation = False
            .GSel6.DataGrid.Enabled = True
            .GSel6.DataGrid.Enabled = False
            .GSel6.gDelete.Visible = False
            .GSel6.gInsert.Visible = False
            .GSel6.gEdit.Visible = False
            .GSel6.gCustom.Visible = False
            .GSel6.gOptions.Visible = False
            .GSel6.gOK.Visible = True
            .GSel6.gCancel.Visible = True
        End With 'oCliScres

        Assisdev_Enabler(True)

    End Sub 'ActionOn_g6_Edit_Click

    Friend Sub ActionOn_g6_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .BindingContext(ds_Assisdev.Tables(0)).RemoveAt(.GSel6.DataGrid.CurrentRowIndex)
            ds_Assisdev.Tables(0).Rows(.GSel6.DataGrid.CurrentRowIndex).EndEdit()
            da_Assisdev.Update(ds_Assisdev.Tables(0))
        End With 'oCliScres

    End Sub 'ActionOn_g6_Delete_Click

    Friend Sub ActionOn_g6_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            ds_Assisdev.Tables(0).Rows(.GSel6.DataGrid.CurrentRowIndex).EndEdit()
            da_Assisdev.Update(ds_Assisdev.Tables(0))
            .GSel6.gDelete.Visible = True
            .GSel6.gInsert.Visible = True
            .GSel6.gEdit.Visible = True
            .GSel6.gCustom.Visible = .GSel6.HasCustom
            .GSel6.gOptions.Visible = .GSel6.HasOptions
            .GSel6.gOK.Visible = False
            .GSel6.gCancel.Visible = False
            .GSel6.gInsert.Enabled = permitted("Assisdev", "Insert")
            .GSel6.gEdit.Enabled = permitted("Assisdev", "Update")
            .GSel6.gDelete.Enabled = permitted("Assisdev", "Delete")
        End With 'oCliScres

        Assisdev_Enabler(False)

    End Sub 'ActionOn_g6_OK_Click

    Friend Sub ActionOn_g6_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .BindingContext(ds_Assisdev.Tables(0)).CancelCurrentEdit()
            ds_Assisdev.Tables(0).Rows(.GSel6.DataGrid.CurrentRowIndex).RejectChanges()
            If InEdit Then
                ds_Assisdev.Tables(0).Rows(.GSel6.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(ds_Assisdev.Tables(0)).RemoveAt(.GSel6.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel6.DataGrid.DataSource, .GSel6.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel6.DataGrid.Refresh()
            .GSel6.gDelete.Visible = True
            .GSel6.gInsert.Visible = True
            .GSel6.gEdit.Visible = True
            .GSel6.gDelete.Enabled = permitted("Assisdev", "Insert")
            .GSel6.gInsert.Enabled = permitted("Assisdev", "Insert")
            .GSel6.gEdit.Enabled = permitted("Assisdev", "Insert")
            .GSel6.gCustom.Visible = .GSel6.HasCustom
            .GSel6.gOptions.Visible = .GSel6.HasOptions
            .GSel6.gOK.Visible = False
            .GSel6.gCancel.Visible = False
        End With 'oCliScres

        Assisdev_Enabler(False)

    End Sub 'ActionOn_g6_Cancel_Click

    Friend Sub ActionOn_g7_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .GSel7.gDelete.Visible = False
            .GSel7.gInsert.Visible = False
            .GSel7.gEdit.Visible = False
            .GSel7.gOptions.Visible = False
            .GSel7.gCustom.Visible = False
            .GSel7.gOK.Visible = True
            .GSel7.gCancel.Visible = True
            .GSel7.DataGrid.ReadOnly = False
            .GSel7.DataGrid.AllowNavigation = True
            .GSel7.DataGrid.Enabled = True
            Try
                .BindingContext(ds_Schedule.Tables(0)).EndCurrentEdit()
                .BindingContext(ds_Schedule.Tables(0)).Position = .BindingContext(ds_Schedule.Tables(0)).Count - 1
                .BindingContext(ds_Schedule.Tables(0)).AddNew()
                .BindingContext(ds_Schedule.Tables(0)).Position = .BindingContext(ds_Schedule.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(ds_Schedule.Tables(0)).Position
                Dim z As Integer
                For z = 0 To ds_Schedule.Tables(0).Columns.Count - 1
                    If ds_Schedule.Tables(0).Columns(z).DataType.Name = "String" Then
                        ds_Schedule.Tables(0).Rows(NewRowDex)(z) = ""
                    ElseIf ds_Schedule.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                           ds_Schedule.Tables(0).Columns(z).DataType.Name = "Double" Or _
                           ds_Schedule.Tables(0).Columns(z).DataType.Name = "Single" Then
                        ds_Schedule.Tables(0).Rows(NewRowDex)(z) = 0
                    ElseIf ds_Schedule.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                        ds_Schedule.Tables(0).Rows(NewRowDex)(z) = False
                    ElseIf ds_Schedule.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                        ds_Schedule.Tables(0).Rows(NewRowDex)(z) = #1/1/1900#
                    Else
                        MsgBox("Unhandled datatype in Gsel Insert:  " + ds_Schedule.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to DataGrid7 Insert")
                    End If
                Next
                .GSel7.DataGrid.CurrentRowIndex = .BindingContext(ds_Schedule.Tables(0)).Count - 1
                .GSel7.DataGrid.Refresh()
                ds_Schedule.Tables("Schedule").Rows(.GSel7.DataGrid.CurrentRowIndex)(ds_Schedule.Tables(0).Columns.Count - 1) = GetaKey("Schedule")
                Schedule_Enabler(True)
            Catch ex As Exception
                'No Action Taken
            End Try
        End With 'oCliScres

    End Sub 'ActionOn_.Gsel7.gInsert_Click

    Friend Sub ActionOn_g7_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            ds_Schedule.Tables(0).Rows(.GSel7.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel7.DataGrid.ReadOnly = False
            .GSel7.DataGrid.AllowNavigation = False
            .GSel7.DataGrid.Enabled = True
            .GSel7.DataGrid.Enabled = False
            .GSel7.gDelete.Visible = False
            .GSel7.gInsert.Visible = False
            .GSel7.gEdit.Visible = False
            .GSel7.gCustom.Visible = False
            .GSel7.gOptions.Visible = False
            .GSel7.gOK.Visible = True
            .GSel7.gCancel.Visible = True
        End With 'oCliScres

        Schedule_Enabler(True)

    End Sub 'ActionOn_.Gsel7.gEdit_Click

    Friend Sub ActionOn_g7_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .BindingContext(ds_Schedule.Tables(0)).RemoveAt(.GSel7.DataGrid.CurrentRowIndex)
            ds_Schedule.Tables(0).Rows(.GSel7.DataGrid.CurrentRowIndex).EndEdit()
            da_Schedule.Update(ds_Schedule.Tables(0))
        End With 'oCliScres

    End Sub 'ActionOn_.Gsel7.gDelete_Click

    Friend Sub ActionOn_g7_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            ds_Schedule.Tables(0).Rows(.GSel7.DataGrid.CurrentRowIndex).EndEdit()
            da_Schedule.Update(ds_Schedule.Tables(0))
            .GSel7.gDelete.Visible = True
            .GSel7.gInsert.Visible = True
            .GSel7.gEdit.Visible = True
            .GSel7.gCustom.Visible = .GSel7.HasCustom
            .GSel7.gOptions.Visible = .GSel7.HasOptions
            .GSel7.gOK.Visible = False
            .GSel7.gCancel.Visible = False
            .GSel7.gInsert.Enabled = permitted("Schedule", "Insert")
            .GSel7.gEdit.Enabled = permitted("Schedule", "Update")
            .GSel7.gDelete.Enabled = permitted("Schedule", "Delete")
        End With 'oCliScres

        Schedule_Enabler(False)

    End Sub 'ActionOn_.Gsel7.gOK_Click

    Friend Sub ActionOn_g7_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .BindingContext(ds_Schedule.Tables(0)).CancelCurrentEdit()
            ds_Schedule.Tables(0).Rows(.GSel7.DataGrid.CurrentRowIndex).RejectChanges()
            If InEdit Then
                ds_Schedule.Tables(0).Rows(.GSel7.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(ds_Schedule.Tables(0)).RemoveAt(.GSel7.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel7.DataGrid.DataSource, .GSel7.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel7.DataGrid.Refresh()
            .GSel7.gDelete.Visible = True
            .GSel7.gInsert.Visible = True
            .GSel7.gEdit.Visible = True
            .GSel7.gDelete.Enabled = permitted("Schedule", "Insert")
            .GSel7.gInsert.Enabled = permitted("Schedule", "Insert")
            .GSel7.gEdit.Enabled = permitted("Schedule", "Insert")
            .GSel7.gCustom.Visible = .GSel7.HasCustom
            .GSel7.gOptions.Visible = .GSel7.HasOptions
            .GSel7.gOK.Visible = False
            .GSel7.gCancel.Visible = False
        End With 'oCliScres

        Schedule_Enabler(False)

    End Sub 'ActionOn_.Gsel7.gCancel_Click


    Friend Sub ActionOn_objno_Combo_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        '27. schedule.obj_key, ObjNoRay
        Dim z As Integer
        For z = 0 To ObjNoRay.GetUpperBound(0)
            If ObjNoRay(z).ObjNo = oCliScres.objno_Combo.SelectedText Then
                ds_Schedule.Tables(0).Rows(Math.Max(0, oCliScres.GSel7.DataGrid.CurrentRowIndex))(27) = ObjNoRay(z).ObjKey
                Exit For
            End If
        Next
    End Sub 'ActionOn_objno_Combo_SelectedIndexChanged

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oCliScres.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

    Friend Sub ActionOnAssisdev_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .assisdev_Edit.Text
            ControlBeingChecked = .assisdev_Edit
        End With 'oCliScres

    End Sub 'ActionOnAssisdev_Edit_GotFocus

    Friend Sub ActionOnAdaptdev_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .adaptdev_Edit.Text
            ControlBeingChecked = .adaptdev_Edit
        End With 'oCliScres

    End Sub 'ActionOnAdaptdev_Edit_GotFocus

    Friend Sub ActionOnTitle_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .title_Text.Text
            ControlBeingChecked = .title_Text
        End With 'oCliScres

    End Sub 'ActionOnTitle_Text_GotFocus

    Friend Sub ActionOnSupp_notes_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .supp_notes_Edit.Text
            ControlBeingChecked = .supp_notes_Edit
        End With 'oCliScres

    End Sub 'ActionOnSupp_notes_Edit_GotFocus

    Friend Sub ActionOnDental_edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .dental_edit.Text
            ControlBeingChecked = .dental_edit
        End With 'oCliScres

    End Sub 'ActionOnDental_edit_GotFocus

    Friend Sub ActionOnGen_diag_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .gen_diag_Edit.Text
            ControlBeingChecked = .gen_diag_Edit
        End With 'oCliScres

    End Sub 'ActionOnGen_diag_Edit_GotFocus

    Friend Sub ActionOnAllerg_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .allerg_Edit.Text
            ControlBeingChecked = .allerg_Edit
        End With 'oCliScres

    End Sub 'ActionOnAllerg_Edit_GotFocus

    Friend Sub ActionOnMed_alert_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .med_alert_Edit.Text
            ControlBeingChecked = .med_alert_Edit
        End With 'oCliScres

    End Sub 'ActionOnMed_alert_Edit_GotFocus

    Friend Sub ActionOnMed_adapt_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .med_adapt_Edit.Text
            ControlBeingChecked = .med_adapt_Edit
        End With 'oCliScres

    End Sub 'ActionOnMed_adapt_Edit_GotFocus

    Friend Sub ActionOnDiet_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .diet_Edit.Text
            ControlBeingChecked = .diet_Edit
        End With 'oCliScres

    End Sub 'ActionOnDiet_Edit_GotFocus

    Friend Sub ActionOnId_marks_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .id_marks_Edit.Text
            ControlBeingChecked = .id_marks_Edit
        End With 'oCliScres

    End Sub 'ActionOnId_marks_Edit_GotFocus

    Friend Sub ActionOnBehavadapt_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .behavadapt_Text.Text
            ControlBeingChecked = .behavadapt_Text
        End With 'oCliScres

    End Sub 'ActionOnBehavadapt_Text_GotFocus

    Friend Sub ActionOnVisitor_rs_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .visitor_rs_Edit.Text
            ControlBeingChecked = .visitor_rs_Edit
        End With 'oCliScres

    End Sub 'ActionOnVisitor_rs_Edit_GotFocus

    Friend Sub ActionOnRelig_note_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .relig_note_Edit.Text
            ControlBeingChecked = .relig_note_Edit
        End With 'oCliScres

    End Sub 'ActionOnRelig_note_Edit_GotFocus

    Friend Sub ActionOnTreason_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .treason_Edit.Text
            ControlBeingChecked = .treason_Edit
        End With 'oCliScres

    End Sub 'ActionOnTreason_Edit_GotFocus

    Friend Sub ActionOnDiscsum_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .discsum_Edit.Text
            ControlBeingChecked = .discsum_Edit
        End With 'oCliScres

    End Sub 'ActionOnDiscsum_Edit_GotFocus

    Friend Sub ActionOnFam_contacts_notes_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .fam_contacts_notes_Edit.Text
            ControlBeingChecked = .fam_contacts_notes_Edit
        End With 'oCliScres

    End Sub 'ActionOnFam_contacts_notes_Edit_GotFocus

    Friend Sub ActionOnReason4_Edit_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .reason4_Edit.Text
            ControlBeingChecked = .reason4_Edit
        End With 'oCliScres

    End Sub 'ActionOnReason4_Edit_TextChanged

    Friend Sub ActionOnSeffects_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .seffects_Edit.Text
            ControlBeingChecked = .seffects_Edit
        End With 'oCliScres

    End Sub 'ActionOnSeffects_Edit_GotFocus

    Friend Sub ActionOnMed_notes_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .med_notes_Edit.Text
            ControlBeingChecked = .med_notes_Edit
        End With 'oCliScres

    End Sub 'ActionOnMed_notes_Edit_GotFocus

    Friend Sub ActionOnHow2get1_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCliScres
            .btnSpellChkr.Enabled = True
            TextToCheck = .how2get1_Edit.Text
            ControlBeingChecked = .how2get1_Edit
        End With 'oCliScres

    End Sub 'ActionOnHow2get1_Edit_GotFocus

End Class


'g4_ButtonCount = 0
'If has_g4_Insert Then
'    g4_ButtonCount = g4_ButtonCount + 1
'End If
'If has_g4_Edit Then
'    g4_ButtonCount = g4_ButtonCount + 1
'End If
'If has_g4_Delete Then
'    g4_ButtonCount = g4_ButtonCount + 1
'End If
'If has_g4_Options Then
'    g4_ButtonCount = g4_ButtonCount + 1
'End If
'If has_g4_Custom Then
'    g4_ButtonCount = g4_ButtonCount + 1
'End If
'.g4_Insert.Top = .DataGrid4.Top + .DataGrid4.Height
'.g4_Edit.Top = .DataGrid4.Top + .DataGrid4.Height
'.g4_Delete.Top = .DataGrid4.Top + .DataGrid4.Height
'.g4_Options.Top = .DataGrid4.Top + .DataGrid4.Height
'.g4_Custom.Top = .DataGrid4.Top + .DataGrid4.Height
'.g4_OK.Top = .DataGrid4.Top + .DataGrid4.Height
'.g4_Cancel.Top = .DataGrid4.Top + .DataGrid4.Height
'ratio = (100 / g4_ButtonCount) * 0.01
'If has_g4_Insert Then
'    .g4_Insert.Width = .DataGrid4.Width * ratio
'    .g4_Insert.Left = .DataGrid4.Left
'    If has_g4_Edit Then
'        .g4_Edit.Width = .DataGrid4.Width * ratio
'        .g4_Edit.Left = .g4_Insert.Left + .g4_Insert.Width
'        If has_g4_Delete Then
'            .g4_Delete.Width = .DataGrid4.Width * ratio
'            .g4_Delete.Left = .g4_Edit.Left + .g4_Edit.Width
'            If has_g4_Options Then
'                .g4_Options.Width = .DataGrid4.Width * ratio
'                .g4_Options.Left = .g4_Delete.Left + .g4_Delete.Width
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Options.Left + .g4_Options.Width
'                End If
'            Else
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Delete.Left + .g4_Delete.Width
'                End If
'            End If
'        Else
'            If has_g4_Options Then
'                .g4_Options.Width = .DataGrid4.Width * ratio
'                .g4_Options.Left = .g4_Edit.Left + .g4_Edit.Width
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Options.Left + .g4_Options.Width
'                End If
'            Else
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Edit.Left + .g4_Edit.Width
'                End If
'            End If
'        End If
'    Else
'        If has_g4_Delete Then
'            .g4_Delete.Width = .DataGrid4.Width * ratio
'            .g4_Delete.Left = .g4_Insert.Left + .g4_Insert.Width
'            If has_g4_Options Then
'                .g4_Options.Width = .DataGrid4.Width * ratio
'                .g4_Options.Left = .g4_Delete.Left + .g4_Delete.Width
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Options.Left + .g4_Options.Width
'                End If
'            Else
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Delete.Left + .g4_Delete.Width
'                End If
'            End If
'        Else
'            If has_g4_Options Then
'                .g4_Options.Width = .DataGrid4.Width * ratio
'                .g4_Options.Left = .g4_Insert.Left + .g4_Insert.Width
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Options.Left + .g4_Options.Width
'                End If
'            Else
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Insert.Left + .g4_Insert.Width
'                End If
'            End If
'        End If
'    End If
'Else
'    If has_g4_Edit Then
'        .g4_Edit.Width = .DataGrid4.Width * ratio
'        .g4_Edit.Left = .DataGrid4.Left
'        If has_g4_Delete Then
'            .g4_Delete.Width = .DataGrid4.Width * ratio
'            .g4_Delete.Left = .g4_Edit.Left + .g4_Edit.Width
'            If has_g4_Options Then
'                .g4_Options.Width = .DataGrid4.Width * ratio
'                .g4_Options.Left = .g4_Delete.Left + .g4_Delete.Width
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Options.Left + .g4_Options.Width
'                End If
'            Else
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Delete.Left + .g4_Delete.Width
'                End If
'            End If
'        Else
'            If has_g4_Options Then
'                .g4_Options.Width = .DataGrid4.Width * ratio
'                .g4_Options.Left = .g4_Edit.Left + .g4_Edit.Width
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Options.Left + .g4_Options.Width
'                End If
'            Else
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Edit.Left + .g4_Edit.Width
'                End If
'            End If
'        End If
'    Else
'        If has_g4_Delete Then
'            .g4_Delete.Width = .DataGrid4.Width * ratio
'            .g4_Delete.Left = .DataGrid4.Left
'            If has_g4_Options Then
'                .g4_Options.Width = .DataGrid4.Width * ratio
'                .g4_Options.Left = .g4_Delete.Left + .g4_Delete.Width
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Options.Left + .g4_Options.Width
'                End If
'            Else
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Delete.Left + .g4_Delete.Width
'                End If
'            End If
'        Else
'            If has_g4_Options Then
'                .g4_Options.Width = .DataGrid4.Width * ratio
'                .g4_Options.Left = .DataGrid4.Left
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .g4_Options.Left + .g4_Options.Width
'                End If
'            Else
'                If has_g4_Custom Then
'                    .g4_Custom.Width = .DataGrid4.Width * ratio
'                    .g4_Custom.Left = .DataGrid4.Left
'                End If
'            End If
'        End If
'    End If
'End If
'.g4_OK.Width = .DataGrid4.Width * 0.5
'.g4_Cancel.Width = .g4_OK.Width
'.g4_OK.Left = .DataGrid4.Left
'.g4_Cancel.Left = .g4_OK.Left + .g4_OK.Width
'.g4_Insert.Visible = has_g4_Insert
'.g4_Edit.Visible = has_g4_Edit
'.g4_Delete.Visible = has_g4_Delete
'.g4_Options.Visible = has_g4_Options
'.g4_Custom.Visible = has_g4_Custom
'.g4_OK.Visible = False
'.g4_Cancel.Visible = False
'.g4_Insert.Enabled = permitted("teammemb", "Insert")
'.g4_Edit.Enabled = permitted("teammemb", "Update")
'.g4_Delete.Enabled = permitted("teammemb", "Delete")

'g5_ButtonCount = 0
'If has_g5_Insert Then
'    g5_ButtonCount = g5_ButtonCount + 1
'End If
'If has_g5_Edit Then
'    g5_ButtonCount = g5_ButtonCount + 1
'End If
'If has_g5_Delete Then
'    g5_ButtonCount = g5_ButtonCount + 1
'End If
'If has_g5_Options Then
'    g5_ButtonCount = g5_ButtonCount + 1
'End If
'If has_g5_Custom Then
'    g5_ButtonCount = g5_ButtonCount + 1
'End If
'.g5_Insert.Top = .DataGrid5.Top + .DataGrid5.Height
'.g5_Edit.Top = .DataGrid5.Top + .DataGrid5.Height
'.g5_Delete.Top = .DataGrid5.Top + .DataGrid5.Height
'.g5_Options.Top = .DataGrid5.Top + .DataGrid5.Height
'.g5_Custom.Top = .DataGrid5.Top + .DataGrid5.Height
'.g5_OK.Top = .DataGrid5.Top + .DataGrid5.Height
'.g5_Cancel.Top = .DataGrid5.Top + .DataGrid5.Height
'ratio = (100 / g5_ButtonCount) * 0.01
'If has_g5_Insert Then
'    .g5_Insert.Width = .DataGrid5.Width * ratio
'    .g5_Insert.Left = .DataGrid5.Left
'    If has_g5_Edit Then
'        .g5_Edit.Width = .DataGrid5.Width * ratio
'        .g5_Edit.Left = .g5_Insert.Left + .g5_Insert.Width
'        If has_g5_Delete Then
'            .g5_Delete.Width = .DataGrid5.Width * ratio
'            .g5_Delete.Left = .g5_Edit.Left + .g5_Edit.Width
'            If has_g5_Options Then
'                .g5_Options.Width = .DataGrid5.Width * ratio
'                .g5_Options.Left = .g5_Delete.Left + .g5_Delete.Width
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Options.Left + .g5_Options.Width
'                End If
'            Else
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Delete.Left + .g5_Delete.Width
'                End If
'            End If
'        Else
'            If has_g5_Options Then
'                .g5_Options.Width = .DataGrid5.Width * ratio
'                .g5_Options.Left = .g5_Edit.Left + .g5_Edit.Width
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Options.Left + .g5_Options.Width
'                End If
'            Else
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Edit.Left + .g5_Edit.Width
'                End If
'            End If
'        End If
'    Else
'        If has_g5_Delete Then
'            .g5_Delete.Width = .DataGrid5.Width * ratio
'            .g5_Delete.Left = .g5_Insert.Left + .g5_Insert.Width
'            If has_g5_Options Then
'                .g5_Options.Width = .DataGrid5.Width * ratio
'                .g5_Options.Left = .g5_Delete.Left + .g5_Delete.Width
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Options.Left + .g5_Options.Width
'                End If
'            Else
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Delete.Left + .g5_Delete.Width
'                End If
'            End If
'        Else
'            If has_g5_Options Then
'                .g5_Options.Width = .DataGrid5.Width * ratio
'                .g5_Options.Left = .g5_Insert.Left + .g5_Insert.Width
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Options.Left + .g5_Options.Width
'                End If
'            Else
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Insert.Left + .g5_Insert.Width
'                End If
'            End If
'        End If
'    End If
'Else
'    If has_g5_Edit Then
'        .g5_Edit.Width = .DataGrid5.Width * ratio
'        .g5_Edit.Left = .DataGrid5.Left
'        If has_g5_Delete Then
'            .g5_Delete.Width = .DataGrid5.Width * ratio
'            .g5_Delete.Left = .g5_Edit.Left + .g5_Edit.Width
'            If has_g5_Options Then
'                .g5_Options.Width = .DataGrid5.Width * ratio
'                .g5_Options.Left = .g5_Delete.Left + .g5_Delete.Width
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Options.Left + .g5_Options.Width
'                End If
'            Else
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Delete.Left + .g5_Delete.Width
'                End If
'            End If
'        Else
'            If has_g5_Options Then
'                .g5_Options.Width = .DataGrid5.Width * ratio
'                .g5_Options.Left = .g5_Edit.Left + .g5_Edit.Width
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Options.Left + .g5_Options.Width
'                End If
'            Else
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Edit.Left + .g5_Edit.Width
'                End If
'            End If
'        End If
'    Else
'        If has_g5_Delete Then
'            .g5_Delete.Width = .DataGrid5.Width * ratio
'            .g5_Delete.Left = .DataGrid5.Left
'            If has_g5_Options Then
'                .g5_Options.Width = .DataGrid5.Width * ratio
'                .g5_Options.Left = .g5_Delete.Left + .g5_Delete.Width
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Options.Left + .g5_Options.Width
'                End If
'            Else
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Delete.Left + .g5_Delete.Width
'                End If
'            End If
'        Else
'            If has_g5_Options Then
'                .g5_Options.Width = .DataGrid5.Width * ratio
'                .g5_Options.Left = .DataGrid5.Left
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .g5_Options.Left + .g5_Options.Width
'                End If
'            Else
'                If has_g5_Custom Then
'                    .g5_Custom.Width = .DataGrid5.Width * ratio
'                    .g5_Custom.Left = .DataGrid5.Left
'                End If
'            End If
'        End If
'    End If
'End If
'.g5_OK.Width = .DataGrid5.Width * 0.5
'.g5_Cancel.Width = .g5_OK.Width
'.g5_OK.Left = .DataGrid5.Left
'.g5_Cancel.Left = .g5_OK.Left + .g5_OK.Width
'.g5_Insert.Visible = has_g5_Insert
'.g5_Edit.Visible = has_g5_Edit
'.g5_Delete.Visible = has_g5_Delete
'.g5_Options.Visible = has_g5_Options
'.g5_Custom.Visible = has_g5_Custom
'.g5_OK.Visible = False
'.g5_Cancel.Visible = False
'.g5_Insert.Enabled = permitted("Meds", "Insert")
'.g5_Edit.Enabled = permitted("Meds", "Update")
'.g5_Delete.Enabled = permitted("Meds", "Delete")

'g6_ButtonCount = 0
'If has_g6_Insert Then
'    g6_ButtonCount = g6_ButtonCount + 1
'End If
'If has_g6_Edit Then
'    g6_ButtonCount = g6_ButtonCount + 1
'End If
'If has_g6_Delete Then
'    g6_ButtonCount = g6_ButtonCount + 1
'End If
'If has_g6_Options Then
'    g6_ButtonCount = g6_ButtonCount + 1
'End If
'If has_g6_Custom Then
'    g6_ButtonCount = g6_ButtonCount + 1
'End If
'.g6_Insert.Top = .DataGrid6.Top + .DataGrid6.Height
'.g6_Edit.Top = .DataGrid6.Top + .DataGrid6.Height
'.g6_Delete.Top = .DataGrid6.Top + .DataGrid6.Height
'.g6_Options.Top = .DataGrid6.Top + .DataGrid6.Height
'.g6_Custom.Top = .DataGrid6.Top + .DataGrid6.Height
'.g6_OK.Top = .DataGrid6.Top + .DataGrid6.Height
'.g6_Cancel.Top = .DataGrid6.Top + .DataGrid6.Height
'ratio = (100 / g6_ButtonCount) * 0.01
'If has_g6_Insert Then
'    .g6_Insert.Width = .DataGrid6.Width * ratio
'    .g6_Insert.Left = .DataGrid6.Left
'    If has_g6_Edit Then
'        .g6_Edit.Width = .DataGrid6.Width * ratio
'        .g6_Edit.Left = .g6_Insert.Left + .g6_Insert.Width
'        If has_g6_Delete Then
'            .g6_Delete.Width = .DataGrid6.Width * ratio
'            .g6_Delete.Left = .g6_Edit.Left + .g6_Edit.Width
'            If has_g6_Options Then
'                .g6_Options.Width = .DataGrid6.Width * ratio
'                .g6_Options.Left = .g6_Delete.Left + .g6_Delete.Width
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Options.Left + .g6_Options.Width
'                End If
'            Else
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Delete.Left + .g6_Delete.Width
'                End If
'            End If
'        Else
'            If has_g6_Options Then
'                .g6_Options.Width = .DataGrid6.Width * ratio
'                .g6_Options.Left = .g6_Edit.Left + .g6_Edit.Width
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Options.Left + .g6_Options.Width
'                End If
'            Else
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Edit.Left + .g6_Edit.Width
'                End If
'            End If
'        End If
'    Else
'        If has_g6_Delete Then
'            .g6_Delete.Width = .DataGrid6.Width * ratio
'            .g6_Delete.Left = .g6_Insert.Left + .g6_Insert.Width
'            If has_g6_Options Then
'                .g6_Options.Width = .DataGrid6.Width * ratio
'                .g6_Options.Left = .g6_Delete.Left + .g6_Delete.Width
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Options.Left + .g6_Options.Width
'                End If
'            Else
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Delete.Left + .g6_Delete.Width
'                End If
'            End If
'        Else
'            If has_g6_Options Then
'                .g6_Options.Width = .DataGrid6.Width * ratio
'                .g6_Options.Left = .g6_Insert.Left + .g6_Insert.Width
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Options.Left + .g6_Options.Width
'                End If
'            Else
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Insert.Left + .g6_Insert.Width
'                End If
'            End If
'        End If
'    End If
'Else
'    If has_g6_Edit Then
'        .g6_Edit.Width = .DataGrid6.Width * ratio
'        .g6_Edit.Left = .DataGrid6.Left
'        If has_g6_Delete Then
'            .g6_Delete.Width = .DataGrid6.Width * ratio
'            .g6_Delete.Left = .g6_Edit.Left + .g6_Edit.Width
'            If has_g6_Options Then
'                .g6_Options.Width = .DataGrid6.Width * ratio
'                .g6_Options.Left = .g6_Delete.Left + .g6_Delete.Width
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Options.Left + .g6_Options.Width
'                End If
'            Else
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Delete.Left + .g6_Delete.Width
'                End If
'            End If
'        Else
'            If has_g6_Options Then
'                .g6_Options.Width = .DataGrid6.Width * ratio
'                .g6_Options.Left = .g6_Edit.Left + .g6_Edit.Width
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Options.Left + .g6_Options.Width
'                End If
'            Else
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Edit.Left + .g6_Edit.Width
'                End If
'            End If
'        End If
'    Else
'        If has_g6_Delete Then
'            .g6_Delete.Width = .DataGrid6.Width * ratio
'            .g6_Delete.Left = .DataGrid6.Left
'            If has_g6_Options Then
'                .g6_Options.Width = .DataGrid6.Width * ratio
'                .g6_Options.Left = .g6_Delete.Left + .g6_Delete.Width
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Options.Left + .g6_Options.Width
'                End If
'            Else
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Delete.Left + .g6_Delete.Width
'                End If
'            End If
'        Else
'            If has_g6_Options Then
'                .g6_Options.Width = .DataGrid6.Width * ratio
'                .g6_Options.Left = .DataGrid6.Left
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .g6_Options.Left + .g6_Options.Width
'                End If
'            Else
'                If has_g6_Custom Then
'                    .g6_Custom.Width = .DataGrid6.Width * ratio
'                    .g6_Custom.Left = .DataGrid6.Left
'                End If
'            End If
'        End If
'    End If
'End If
'.g6_OK.Width = .DataGrid6.Width * 0.5
'.g6_Cancel.Width = .g6_OK.Width
'.g6_OK.Left = .DataGrid6.Left
'.g6_Cancel.Left = .g6_OK.Left + .g6_OK.Width
'.g6_Insert.Visible = has_g6_Insert
'.g6_Edit.Visible = has_g6_Edit
'.g6_Delete.Visible = has_g6_Delete
'.g6_Options.Visible = has_g6_Options
'.g6_Custom.Visible = has_g6_Custom
'.g6_OK.Visible = False
'.g6_Cancel.Visible = False
'.g6_Insert.Enabled = permitted("Assisdev", "Insert")
'.g6_Edit.Enabled = permitted("Assisdev", "Update")
'.g6_Delete.Enabled = permitted("Assisdev", "Delete")

'g7_ButtonCount = 0
'If has_g7_Insert Then
'    g7_ButtonCount = g7_ButtonCount + 1
'End If
'If has_g7_Edit Then
'    g7_ButtonCount = g7_ButtonCount + 1
'End If
'If has_g7_Delete Then
'    g7_ButtonCount = g7_ButtonCount + 1
'End If
'If has_g7_Options Then
'    g7_ButtonCount = g7_ButtonCount + 1
'End If
'If has_g7_Custom Then
'    g7_ButtonCount = g7_ButtonCount + 1
'End If
'.g7_Insert.Top = .DataGrid7.Top + .DataGrid7.Height
'.g7_Edit.Top = .DataGrid7.Top + .DataGrid7.Height
'.g7_Delete.Top = .DataGrid7.Top + .DataGrid7.Height
'.g7_Options.Top = .DataGrid7.Top + .DataGrid7.Height
'.g7_Custom.Top = .DataGrid7.Top + .DataGrid7.Height
'.g7_OK.Top = .DataGrid7.Top + .DataGrid7.Height
'.g7_Cancel.Top = .DataGrid7.Top + .DataGrid7.Height
'ratio = (100 / g7_ButtonCount) * 0.01
'If has_g7_Insert Then
'    .g7_Insert.Width = .DataGrid7.Width * ratio
'    .g7_Insert.Left = .DataGrid7.Left
'    If has_g7_Edit Then
'        .g7_Edit.Width = .DataGrid7.Width * ratio
'        .g7_Edit.Left = .g7_Insert.Left + .g7_Insert.Width
'        If has_g7_Delete Then
'            .g7_Delete.Width = .DataGrid7.Width * ratio
'            .g7_Delete.Left = .g7_Edit.Left + .g7_Edit.Width
'            If has_g7_Options Then
'                .g7_Options.Width = .DataGrid7.Width * ratio
'                .g7_Options.Left = .g7_Delete.Left + .g7_Delete.Width
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Options.Left + .g7_Options.Width
'                End If
'            Else
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Delete.Left + .g7_Delete.Width
'                End If
'            End If
'        Else
'            If has_g7_Options Then
'                .g7_Options.Width = .DataGrid7.Width * ratio
'                .g7_Options.Left = .g7_Edit.Left + .g7_Edit.Width
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Options.Left + .g7_Options.Width
'                End If
'            Else
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Edit.Left + .g7_Edit.Width
'                End If
'            End If
'        End If
'    Else
'        If has_g7_Delete Then
'            .g7_Delete.Width = .DataGrid7.Width * ratio
'            .g7_Delete.Left = .g7_Insert.Left + .g7_Insert.Width
'            If has_g7_Options Then
'                .g7_Options.Width = .DataGrid7.Width * ratio
'                .g7_Options.Left = .g7_Delete.Left + .g7_Delete.Width
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Options.Left + .g7_Options.Width
'                End If
'            Else
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Delete.Left + .g7_Delete.Width
'                End If
'            End If
'        Else
'            If has_g7_Options Then
'                .g7_Options.Width = .DataGrid7.Width * ratio
'                .g7_Options.Left = .g7_Insert.Left + .g7_Insert.Width
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Options.Left + .g7_Options.Width
'                End If
'            Else
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Insert.Left + .g7_Insert.Width
'                End If
'            End If
'        End If
'    End If
'Else
'    If has_g7_Edit Then
'        .g7_Edit.Width = .DataGrid7.Width * ratio
'        .g7_Edit.Left = .DataGrid7.Left
'        If has_g7_Delete Then
'            .g7_Delete.Width = .DataGrid7.Width * ratio
'            .g7_Delete.Left = .g7_Edit.Left + .g7_Edit.Width
'            If has_g7_Options Then
'                .g7_Options.Width = .DataGrid7.Width * ratio
'                .g7_Options.Left = .g7_Delete.Left + .g7_Delete.Width
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Options.Left + .g7_Options.Width
'                End If
'            Else
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Delete.Left + .g7_Delete.Width
'                End If
'            End If
'        Else
'            If has_g7_Options Then
'                .g7_Options.Width = .DataGrid7.Width * ratio
'                .g7_Options.Left = .g7_Edit.Left + .g7_Edit.Width
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Options.Left + .g7_Options.Width
'                End If
'            Else
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Edit.Left + .g7_Edit.Width
'                End If
'            End If
'        End If
'    Else
'        If has_g7_Delete Then
'            .g7_Delete.Width = .DataGrid7.Width * ratio
'            .g7_Delete.Left = .DataGrid7.Left
'            If has_g7_Options Then
'                .g7_Options.Width = .DataGrid7.Width * ratio
'                .g7_Options.Left = .g7_Delete.Left + .g7_Delete.Width
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Options.Left + .g7_Options.Width
'                End If
'            Else
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Delete.Left + .g7_Delete.Width
'                End If
'            End If
'        Else
'            If has_g7_Options Then
'                .g7_Options.Width = .DataGrid7.Width * ratio
'                .g7_Options.Left = .DataGrid7.Left
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .g7_Options.Left + .g7_Options.Width
'                End If
'            Else
'                If has_g7_Custom Then
'                    .g7_Custom.Width = .DataGrid7.Width * ratio
'                    .g7_Custom.Left = .DataGrid7.Left
'                End If
'            End If
'        End If
'    End If
'End If
'.g7_OK.Width = .DataGrid7.Width * 0.5
'.g7_Cancel.Width = .g7_OK.Width
'.g7_OK.Left = .DataGrid7.Left
'.g7_Cancel.Left = .g7_OK.Left + .g7_OK.Width
'.g7_Insert.Visible = has_g7_Insert
'.g7_Edit.Visible = has_g7_Edit
'.g7_Delete.Visible = has_g7_Delete
'.g7_Options.Visible = has_g7_Options
'.g7_Custom.Visible = has_g7_Custom
'.g7_OK.Visible = False
'.g7_Cancel.Visible = False
'.g7_Insert.Enabled = permitted("Schedule", "Insert")
'.g7_Edit.Enabled = permitted("Schedule", "Update")
'.g7_Delete.Enabled = permitted("Schedule", "Delete")
