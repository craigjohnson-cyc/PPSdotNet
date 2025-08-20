Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
'Imports PPSmain.AI
Public Class cusBehaviorAI

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oAI As cntAI

    'Friend origHeight As Integer
    'Friend origWidth As Integer
    'Friend MouseIsDown = 0

    'Data Adapters
    Friend daAI As New OdbcDataAdapter
    Friend daAI_Injur As New OdbcDataAdapter
    Friend daPicture As New OdbcDataAdapter

    'Data Sets
    Friend dsAI As New DataSet
    Friend dsAI_Injur As New DataSet
    Friend dsPicture As New DataSet

    'Connections
    Private AIConnection As New OdbcConnection(strconn)
    Private PictureConnection As New OdbcConnection(strconn)
    Private AI_InjurConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private AICmd As OdbcCommand
    Private PictureCmd As OdbcCommand
    Private AI_InjurCmd As OdbcCommand

    'ODBC Transactions
    Private AITrans As OdbcTransaction
    Private PictureTrans As OdbcTransaction
    Private AI_InjurTrans As OdbcTransaction

    'Transaction Flags
    Friend PictureTransCommitted As Boolean
    Friend AITransCommitted As Boolean
    Friend AI_InjurTransCommitted As Boolean

    Friend inedit As Boolean
    Friend AllStaffTable As New DataTable
    Friend OrigPicBoxWidth As Integer
    Friend OrigPicBoxHeight As Integer


    Private AI_Injur_Bodypart(0) As String
    Private AI_Injur_Injury(0) As String
    Private AI_Injur_Severity(0) As String
    Private AI_LivUnit(0) As String
    Private AI_Nature(0) As String
    Private AI_Place(0) As String
    Private AI_Nurse(0) As String
    Private AI_Doctor(0) As String

    Private nCurrentCli As Integer = -9


    Friend Sub ActionOnAI_Load(ByRef oCtrl As cntAI, ByRef oForm As PPSDotNet.Form1)

        PictureTransCommitted = True
        AITransCommitted = True
        AI_InjurTransCommitted = True
        'oAI = PPSmain.AI

        oAI = oCtrl
        oMainForm = oForm

        ' Bind the various container controls 
        ' to procedures of this class
        '------------------------------------
        PerformLogicBindings()

        If openclikey <> nCurrentCli Then
            If nCurrentCli = -9 Then
                'Load Data
                '---------
                LoadAIrays()
                LoadAI()
                LoadInjur()
                LoadPictures()

                'Initial load, format container
                '------------------------------
                FormatContainer()
            Else
                'Empty all datasets
                '------------------
                dsAI.Clear()
                dsAI_Injur.Clear()
                dsPicture.Clear()
                'Load Data
                '---------
                LoadAI()
                LoadInjur()
                LoadPictures()
            End If
            nCurrentCli = openclikey

        Else
            'Restablish the SQL Transactions
            '-------------------------------
            StartAITransaction()
            StartAIInjurTransaction()
            StartPictureTransaction()
            'just redisplay the CliScres container
            '-------------------------------------
        End If


        '.ShowDialog()
        oAI.Visible = True
        oAI.btnSpellChkr.Enabled = False

    End Sub 'ActionOnAI_Load

    Private Sub PerformLogicBindings()

        With oAI
            AddHandler .GSel3.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel3_DataGrid_CurrentCellChanged
            AddHandler .GSel3.gInsert.Click, AddressOf ActionOn_Gsel3_Insert_Click
            AddHandler .GSel3.gEdit.Click, AddressOf ActionOn_Gsel3_Edit_Click
            AddHandler .GSel3.gDelete.Click, AddressOf ActionOn_Gsel3_Delete_Click
            AddHandler .GSel3.gOK.Click, AddressOf ActionOn_Gsel3_Ok_Click
            AddHandler .GSel3.gCancel.Click, AddressOf ActionOn_Gsel3_Cancel_Click
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel1_DataGrid_CurrentCellChanged
            AddHandler .GSel2.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel2_DataGrid_CurrentCellChanged
            AddHandler .HTextBox7.GotFocus, AddressOf ActionOn_HTextBox7_GotFocus
            AddHandler .TextBox1.GotFocus, AddressOf ActionOn_TextBox1_GotFocus
            AddHandler .TextBox2.GotFocus, AddressOf ActionOn_TextBox2_GotFocus
            AddHandler .CheckBox1.CheckedChanged, AddressOf ActionOn_CheckBox1_CheckedChanged
            AddHandler .CheckBox2.CheckedChanged, AddressOf ActionOn_CheckBox2_CheckedChanged
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_Ok_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel2.gInsert.Click, AddressOf ActionOn_Gsel2_Insert_Click
            AddHandler .GSel2.gEdit.Click, AddressOf ActionOn_Gsel2_Edit_Click
            AddHandler .GSel2.gDelete.Click, AddressOf ActionOn_Gsel2_Delete_Click
            AddHandler .GSel2.gOK.Click, AddressOf ActionOn_Gsel2_OK_Click
            AddHandler .GSel2.gCancel.Click, AddressOf ActionOn_Gsel2_Cancel_Click
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .ComboBox1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox5.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .HTextBox6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .ComboBox2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .ComboBox3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .PictureBox1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .CheckBox2.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oAI
    End Sub

    Private Sub FormatContainer()
        With oAI
            'origHeight = .Height
            'origWidth = .Width
            'origHeight = .ClientSize.Height
            'origWidth = .ClientSize.Width
            '.Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            '.Width = PPSMainForm.ClientRectangle.Width
            '.Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            '.Left = 0
            'ResizeMe2(oAI)

            .GSel1.HasOptions = False
            .GSel1.HasCustom = False
            .GSel2.HasOptions = True
            .GSel2.HasCustom = False
            .GSel3.HasOptions = False
            .GSel3.HasCustom = False
            OrigPicBoxWidth = .PictureBox1.Width
            OrigPicBoxHeight = .PictureBox1.Height
            .GSel2.gOptions.Visible = False

            AllStaffTable.Columns.Add("StaffName")
            AllStaffTable.Columns.Add("StaffKey")
            Dim r As Integer
            For r = 0 To allStaff.GetUpperBound(0)
                AllStaffTable.Rows.Add(New Object() {allStaff(r).StaffName, allStaff(r).StaffKey})
            Next
            '.WriterCombo.DataSource = AllStaffTable
            '.WriterCombo.DisplayMember = "StaffName"
            '.WriterCombo.ValueMember = "StaffKey"

            .GSel1.DataGrid.DataSource = dsAI
            .GSel1.DataGrid.DataMember = "AI"
            Dim myDataCol1 As New DataGridComboBoxColumn
            Dim myDataCol2 As New DataGridComboBoxColumn
            Dim myDataCol3 As New DataGridTextBoxColumn
            Dim ts1 As New DataGridTableStyle
            ts1.PreferredRowHeight = 30
            ts1.MappingName = "AI"

            FormatGsel("AI", .GSel1)

            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridDatePickerColumn)
                With .Item(0)
                    .HeaderText = "Date"
                    .MappingName = "ddate"
                    .Width = 0.15 * oAI.GSel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                Dim myDataCol4a As New DataGridTimePickerColumn
                'ts1.GridColumnStyles.Add(New DataGridTimePickerColumn)
                'myDataCol4a.datetimepicker.format = DateTimePickerFormat.Time
                ts1.GridColumnStyles.Add(myDataCol4a)
                With .Item(1)
                    .HeaderText = "Time"
                    .MappingName = "t_time"
                    .Width = 0.2 * oAI.GSel1.DataGrid.Width
                    .NullText = String.Empty
                End With

                Dim z As Integer
                For z = 0 To AI_LivUnit.GetUpperBound(0)
                    myDataCol1.ComboBox.Items.Add(AI_LivUnit(z))
                Next
                myDataCol1.ComboBox.Name = "Livunit"
                'myDataCol1.ComboBox.Height = 28 '(0.5 * myDataCol1.ComboBox.Height) + myDataCol1.ComboBox.Height
                myDataCol1.ComboBox.Width = 0.3 * oAI.GSel1.DataGrid.Width
                Dim makeit As Single
                makeit = oAI.Label1.Font.Size - 1
                myDataCol1.ComboBox.Font = New System.Drawing.Font(DirectCast(myDataCol1.ComboBox.Font.Name, String), makeit, myDataCol1.ComboBox.Font.Style)
                ts1.GridColumnStyles.Add(myDataCol1)
                With .Item(2)
                    .HeaderText = "Location"
                    .MappingName = "location"
                    .Width = 0.37 * oAI.GSel1.DataGrid.Width
                    .NullText = String.Empty
                End With


                For z = 0 To AI_Nature.GetUpperBound(0)
                    myDataCol2.ComboBox.Items.Add(AI_Nature(z))
                Next
                myDataCol2.ComboBox.Name = "Nature"
                'myDataCol2.ComboBox.Height = (0.5 * myDataCol2.ComboBox.Height) + myDataCol2.ComboBox.Height
                myDataCol2.ComboBox.Width = 0.3 * oAI.GSel1.DataGrid.Width
                makeit = oAI.Label1.Font.Size - 1
                myDataCol2.ComboBox.Font = New System.Drawing.Font(DirectCast(myDataCol2.ComboBox.Font.Name, String), makeit, myDataCol2.ComboBox.Font.Style)
                myDataCol2.ComboBox.ItemHeight = 12
                ts1.GridColumnStyles.Add(myDataCol2)
                With .Item(3)
                    .HeaderText = "Nature"
                    .MappingName = "nature"
                    .Width = 0.37 * oAI.GSel1.DataGrid.Width  '120
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol3)
                oAI.GSel1.DataGrid.TableStyles.Add(ts1)
            End With

            .GSel1.DataGrid.CaptionVisible = False
            .GSel1.gInsert.Enabled = permitted("AI", "Insert")
            .GSel1.gEdit.Enabled = permitted("AI", "Update")
            .GSel1.gDelete.Enabled = permitted("AI", "Delete")


            '.g1Insert.Width = .DataGrid1.Width * 0.33
            '.g1Insert.Left = .DataGrid1.Left
            '.g1Edit.Left = .g1Insert.Left + .g1Insert.Width
            '.g1Edit.Width = .DataGrid1.Width * 0.33
            '.g1Delete.Width = .DataGrid1.Width * 0.33
            '.g1Delete.Left = .g1Edit.Left + .g1Edit.Width
            ''.g1Options.Width = .DataGrid1.Width * 0.2
            ''.g1Custom.Width = .DataGrid1.Width * 0.2
            ''.g1Options.Left = .g1Delete.Left + .g1Delete.Width
            ''.g1Custom.Left = .g1Options.Left + .g1Options.Width
            '.g1Ok.Width = .DataGrid1.Width * 0.5
            '.g1Ok.Left = .DataGrid1.Left
            '.g1Cancel.Width = .DataGrid1.Width * 0.5
            '.g1Cancel.Left = .g1Ok.Left + .g1Ok.Width
            '.g1Ok.Visible = False
            '.g1Cancel.Visible = False

            ' 0. location, 
            ' 1. nature, 
            .ComboBox1.DataBindings.Add("Text", dsAI, "AI.place") ' 2. place, 
            .ComboBox1.DataSource = AI_Place
            .HTextBox1.DataBindings.Add("Text", dsAI, "AI.aggfirst") ' 3. aggfirst, 
            .HTextBox2.DataBindings.Add("Text", dsAI, "AI.agglast") ' 4. agglast, 
            .HTextBox3.DataBindings.Add("Text", dsAI, "AI.repobyfirs") ' 5. repobyfirs, 
            .HTextBox4.DataBindings.Add("Text", dsAI, "AI.repobylast") ' 6. repobylast, 
            .HTextBox5.DataBindings.Add("Text", dsAI, "AI.witfirst") ' 7. witfirst, 
            .HTextBox6.DataBindings.Add("Text", dsAI, "AI.witlast") ' 8. witlast, 
            .ComboBox2.DataBindings.Add("Text", dsAI, "AI.nurse") ' 9. nurse, 
            .ComboBox2.DataSource = AI_Nurse
            .ComboBox3.DataBindings.Add("Text", dsAI, "AI.doctor") '10. doctor,
            .ComboBox3.DataSource = AI_Doctor
            '11. toldadvoca,
            '12. toldparent,
            .TextBox1.DataBindings.Add("Text", dsAI, "AI.account") '13. account,
            .TextBox2.DataBindings.Add("Text", dsAI, "AI.response") '14. response,
            .HTextBox7.DataBindings.Add("Text", dsAI, "AI.sublocatio") '15. sublocatio,
            '16. ddate,
            '17. client_key,
            '18. ai_key 

            .GSel2.DataGrid.DataSource = dsAI_Injur
            .GSel2.DataGrid.DataMember = "AI_Injur"
            Dim myDataCol10 As New DataGridComboBoxColumn
            Dim myDataCol11 As New DataGridComboBoxColumn
            Dim myDataCol12 As New DataGridComboBoxColumn
            Dim ts2 As New DataGridTableStyle
            ts2.MappingName = "AI_Injur"

            FormatGsel("AI_Injur", .GSel2)

            With ts2.GridColumnStyles
                Dim z As Integer
                For z = 0 To AI_Injur_Bodypart.GetUpperBound(0)
                    myDataCol10.ComboBox.Items.Add(AI_Injur_Bodypart(z))
                Next
                myDataCol10.ComboBox.Name = "Bodypart"
                'mydatacol10.ComboBox.DisplayMember=
                'mydatacol10.ComboBox.ValueMember=
                myDataCol10.ComboBox.Height = (0.5 * myDataCol10.ComboBox.Height) + myDataCol10.ComboBox.Height
                myDataCol10.ComboBox.Width = 0.3 * oAI.GSel2.DataGrid.Width
                Dim makeit As Single
                makeit = oAI.Label1.Font.Size - 1
                myDataCol10.ComboBox.Font = New System.Drawing.Font(DirectCast(myDataCol1.ComboBox.Font.Name, String), makeit, myDataCol10.ComboBox.Font.Style)
                ts2.GridColumnStyles.Add(myDataCol10)
                With .Item(0)
                    .HeaderText = "Body Part"
                    .MappingName = "bodypart"
                    .Width = 0.33 * oAI.GSel2.DataGrid.Width
                    .NullText = String.Empty
                End With

                For z = 0 To AI_Injur_Injury.GetUpperBound(0)
                    myDataCol11.ComboBox.Items.Add(AI_Injur_Injury(z))
                Next
                myDataCol11.ComboBox.Name = "Injury"
                'mydatacol11.ComboBox.DisplayMember=
                'mydatacol11.ComboBox.ValueMember=
                myDataCol11.ComboBox.Height = (0.5 * myDataCol11.ComboBox.Height) + myDataCol11.ComboBox.Height
                myDataCol11.ComboBox.Width = 0.3 * oAI.GSel2.DataGrid.Width
                makeit = oAI.Label1.Font.Size - 1
                myDataCol11.ComboBox.Font = New System.Drawing.Font(DirectCast(myDataCol11.ComboBox.Font.Name, String), makeit, myDataCol11.ComboBox.Font.Style)
                ts2.GridColumnStyles.Add(myDataCol11)
                With .Item(1)
                    .HeaderText = "Injury"
                    .MappingName = "injurytype"
                    .Width = 0.33 * oAI.GSel2.DataGrid.Width
                    .NullText = String.Empty
                End With

                For z = 0 To AI_Injur_Severity.GetUpperBound(0)
                    myDataCol12.ComboBox.Items.Add(AI_Injur_Severity(z))
                Next
                myDataCol12.ComboBox.Name = "Severity"
                'mydatacol12.ComboBox.DisplayMember=
                'mydatacol12.ComboBox.ValueMember=
                myDataCol12.ComboBox.Height = (0.5 * myDataCol12.ComboBox.Height) + myDataCol12.ComboBox.Height
                myDataCol12.ComboBox.Width = 0.3 * oAI.GSel2.DataGrid.Width
                makeit = oAI.Label1.Font.Size - 1
                myDataCol12.ComboBox.Font = New System.Drawing.Font(DirectCast(myDataCol1.ComboBox.Font.Name, String), makeit, myDataCol12.ComboBox.Font.Style)
                ts2.GridColumnStyles.Add(myDataCol12)
                With .Item(2)
                    .HeaderText = "Severity"
                    .MappingName = "severity"
                    .Width = 0.33 * oAI.GSel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                oAI.GSel2.DataGrid.TableStyles.Add(ts2)
            End With
            .GSel2.DataGrid.CaptionVisible = False
            '.g2Insert.Width = .DataGrid2.Width * 0.33
            '.g2Edit.Left = .g2Insert.Left + .g2Insert.Width '+ 1
            '.g2Edit.Width = .DataGrid2.Width * 0.33
            '.g2Delete.Width = .DataGrid2.Width * 0.33
            '.g2Delete.Left = .g2Edit.Left + .g2Edit.Width '+ 1
            .GSel2.gInsert.Enabled = permitted("ai_injur", "Insert")
            .GSel2.gEdit.Enabled = permitted("ai_injur", "Update")
            .GSel2.gDelete.Enabled = permitted("ai_injur", "Delete")
            '.g2OK.Width = .DataGrid2.Width * 0.5
            '.g2Cancel.Width = .g2OK.Width
            '.g2OK.Left = .DataGrid2.Left
            '.g2Cancel.Left = .g2OK.Left + .g2OK.Width
            '.g2Insert.Visible = True
            '.g2Edit.Visible = True
            '.g2Delete.Visible = True
            '.g2OK.Visible = False
            '.g2Cancel.Visible = False


            .GSel3.DataGrid.DataSource = dsPicture
            .GSel3.DataGrid.DataMember = "Picture"

            Dim ts3 As New DataGridTableStyle
            ts3.PreferredRowHeight = 24
            ts3.MappingName = "Picture"
            Dim myDataCol4 As New DataGridTextBoxColumn

            FormatGsel("Picture", .GSel3)

            With ts3.GridColumnStyles
                'ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                .Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Picture Description (50 Chars)"
                    .MappingName = "description"
                    .Width = 0.91 * oAI.GSel3.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts3.GridColumnStyles.Add(myDataCol4)
                oAI.GSel3.DataGrid.TableStyles.Add(ts3)
            End With

            Dim ms As New MemoryStream
            Dim dex As Integer = 0
            If .GSel3.DataGrid.CurrentRowIndex >= 0 Then
                dex = .GSel3.DataGrid.CurrentRowIndex
            Else
                If dsPicture.Tables(0).Rows.Count > 0 Then
                    dex = 0
                Else
                    dex = -1
                End If
            End If
            If dex >= 0 Then
                ms.Write(dsPicture.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex)(0), 0, dsPicture.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex)(0).length)
                Dim imager As New Bitmap(ms)
                ms.Close()
                .PictureBox1.Width = OrigPicBoxWidth
                .PictureBox1.Height = OrigPicBoxHeight
                Dim ImageAspect As Double
                Dim BoxAspect As Double
                ImageAspect = (imager.PhysicalDimension.Height / imager.PhysicalDimension.Width)
                BoxAspect = (.PictureBox1.Height / .PictureBox1.Width)
                If ImageAspect > BoxAspect Then
                    .PictureBox1.Width = .PictureBox1.Width * BoxAspect / ImageAspect
                Else
                    .PictureBox1.Height = .PictureBox1.Height * ImageAspect / BoxAspect
                End If
                .PictureBox1.Image = imager
            Else
                .PictureBox1.Image = Nothing
            End If

            .GSel3.DataGrid.CaptionVisible = False
            '.g3Insert.Width = .DataGrid3.Width * 0.33
            '.g3Edit.Left = .g3Insert.Left + .g3Insert.Width
            '.g3Edit.Width = .DataGrid3.Width * 0.33
            '.g3Delete.Width = .DataGrid3.Width * 0.33
            '.g3Delete.Left = .g3Edit.Left + .g3Edit.Width
            '.g3OK.Width = .DataGrid3.Width * 0.5
            '.g3OK.Left = .DataGrid3.Left
            '.g3Cancel.Width = .DataGrid3.Width * 0.5
            '.g3Cancel.Left = .g3OK.Left + .g3OK.Width
            '.g3OK.Visible = False
            '.g3Cancel.Visible = False

            .GSel3.gInsert.Enabled = permitted("Pictures", "Insert")
            .GSel3.gEdit.Enabled = permitted("Pictures", "Update") And dsPicture.Tables(0).Rows.Count > 0
            .GSel3.gDelete.Enabled = permitted("Pictures", "Delete") And dsPicture.Tables(0).Rows.Count > 0

            enabler(False, "All")
            .btnSpellChkr.Enabled = False

        End With 'oAI

    End Sub
    Private Sub StartAITransaction()
        GetAIConnection()
        AITrans = AIConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        AICmd.Transaction = AITrans
        AITransCommitted = False

    End Sub
    Private Sub LoadAI()
        If AITransCommitted Then
            StartAITransaction()
        End If
        Dim tq As String = ""

        ' 0. Location, 
        ' 1. nature, 
        ' 2. place, AI_Place
        ' 3. aggfirst, 
        ' 4. agglast, 
        ' 5. repobyfirs, 
        ' 6. repobylast, 
        ' 7. witfirst, 
        ' 8. witlast, 
        ' 9. nurse, AI_Nurse
        '10. doctor, AI_Doctor
        '11. toldadvoca,
        '12. toldparent,
        '13. account,
        '14. response,
        '15. sublocatio,
        '16. ddate,
        '17. t_time,
        '18. client_key,
        '19. ai_key 
        tq = "select location,nature,place,aggfirst,agglast,repobyfirs,repobylast,witfirst,witlast,nurse,"
        tq = tq + "doctor,toldadvoca,toldparent,account,response,sublocatio,ddate,t_time,client_key,ai_key from ai where client_key=" + openclikey.ToString.Trim + " order by ddate desc"
        Try
            AICmd.CommandText = tq
            daAI.SelectCommand = AICmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daAI)
            daAI.Fill(dsAI, "AI")
            daAI.InsertCommand = cb.GetInsertCommand()
            Try
                daAI.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "UPDATE AI SET Location=?, nature=?, place=?, aggfirst=?, agglast=?, repobyfirs=?, repobylast=?, witfirst=?, witlast=?, nurse=?, doctor=?, toldadvoca=?, toldparent=?, account=?, response=?, sublocatio=?, ddate=?, t_time=? client_key=?"
                tq = tq + "WHERE  AI_KEY  = ?"
                daAI.UpdateCommand = New OdbcCommand(tq, AIConnection)
                ' 1. LOCATION, 
                daAI.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daAI.UpdateCommand.Parameters(0).SourceColumn = "LOCATION"
                ' 2. NATURE, 
                daAI.UpdateCommand.Parameters.Add("@NATURE", OdbcType.Char)
                daAI.UpdateCommand.Parameters(1).SourceColumn = "NATURE"
                ' 3. PLACE, 
                daAI.UpdateCommand.Parameters.Add("@PLACE", OdbcType.Char)
                daAI.UpdateCommand.Parameters(2).SourceColumn = "PLACE"
                ' 4. AGGFIRST, 
                daAI.UpdateCommand.Parameters.Add("@AGGFIRST", OdbcType.Char)
                daAI.UpdateCommand.Parameters(3).SourceColumn = "AGGFIRST"
                ' 5. AGGLAST, 
                daAI.UpdateCommand.Parameters.Add("@AGGLAST", OdbcType.Char)
                daAI.UpdateCommand.Parameters(4).SourceColumn = "AGGLAST"
                ' 6. REPOBYFIRS, 
                daAI.UpdateCommand.Parameters.Add("@REPOBYFIRS", OdbcType.Char)
                daAI.UpdateCommand.Parameters(5).SourceColumn = "REPOBYFIRS"
                ' 7. REPOBYLAST, 
                daAI.UpdateCommand.Parameters.Add("@REPOBYLAST", OdbcType.Char)
                daAI.UpdateCommand.Parameters(6).SourceColumn = "REPOBYLAST"
                ' 8. WITFIRST, 
                daAI.UpdateCommand.Parameters.Add("@WITFIRST", OdbcType.Char)
                daAI.UpdateCommand.Parameters(7).SourceColumn = "WITFIRST"
                ' 9. WITLAST, 
                daAI.UpdateCommand.Parameters.Add("@WITLAST", OdbcType.Char)
                daAI.UpdateCommand.Parameters(8).SourceColumn = "WITLAST"
                '10. NURSE, 
                daAI.UpdateCommand.Parameters.Add("@NURSE", OdbcType.Char)
                daAI.UpdateCommand.Parameters(9).SourceColumn = "NURSE"
                '11. DOCTOR,
                daAI.UpdateCommand.Parameters.Add("@DOCTOR", OdbcType.Char)
                daAI.UpdateCommand.Parameters(10).SourceColumn = "DOCTOR"
                '12. TOLDADVOCA,
                daAI.UpdateCommand.Parameters.Add("@TOLDADVOCA", OdbcType.Bit)
                daAI.UpdateCommand.Parameters(11).SourceColumn = "TOLDADVOCA"
                '13. TOLDPARENT,
                daAI.UpdateCommand.Parameters.Add("@TOLDPARENT", OdbcType.Bit)
                daAI.UpdateCommand.Parameters(12).SourceColumn = "TOLDPARENT"
                '14. ACCOUNT,
                daAI.UpdateCommand.Parameters.Add("@ACCOUNT", OdbcType.Char)
                daAI.UpdateCommand.Parameters(13).SourceColumn = "ACCOUNT"
                '15. RESPONSE,
                daAI.UpdateCommand.Parameters.Add("@RESPONSE", OdbcType.Char)
                daAI.UpdateCommand.Parameters(14).SourceColumn = "RESPONSE"
                '16. SUBLOCATIO,
                daAI.UpdateCommand.Parameters.Add("@SUBLOCATIO", OdbcType.Char)
                daAI.UpdateCommand.Parameters(15).SourceColumn = "SUBLOCATIO"
                '17. DDATE,
                daAI.UpdateCommand.Parameters.Add("@DDATE", OdbcType.DateTime)
                daAI.UpdateCommand.Parameters(16).SourceColumn = "DDATE"
                '17. T_TIME,
                daAI.UpdateCommand.Parameters.Add("@T_TIME", OdbcType.DateTime)
                daAI.UpdateCommand.Parameters(17).SourceColumn = "T_TIME"
                '19. CLIENT_KEY,
                daAI.UpdateCommand.Parameters.Add("@CLIENT_KEY", OdbcType.Int)
                daAI.UpdateCommand.Parameters(18).SourceColumn = "CLIENT_KEY"
                '20. AI_KEY 
                daAI.UpdateCommand.Parameters.Add("@AI_KEY", OdbcType.Int)
                daAI.UpdateCommand.Parameters(19).SourceColumn = "AI_KEY"
                daAI.UpdateCommand.Transaction = daAI.InsertCommand.Transaction
            End Try
            Try
                daAI.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daAI.DeleteCommand = New OdbcCommand("DELETE AI WHERE AI_KEY = ?", AIConnection)
                daAI.DeleteCommand.Parameters.Add("@AI_KEY", OdbcType.Int)
                daAI.DeleteCommand.Parameters(0).Value = "AI_KEY"
                daAI.DeleteCommand.Transaction = daAI.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access AI table for Client_key = " & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select AI")
        End Try

    End Sub
    Private Sub StartAIInjurTransaction()
        GetAI_InjurConnection()
        AI_InjurTrans = AI_InjurConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        AI_InjurCmd.Transaction = AI_InjurTrans
        AI_InjurTransCommitted = False

    End Sub
    Private Sub LoadInjur()
        If AI_InjurTransCommitted Then
            StartAIInjurTransaction()
        End If
        Dim tq As String = ""
        '0. bodypart, 
        '1. injurytype, 
        '2. severity, 
        '3. ai_key 
        '4. injury_key 
        tq = "select bodypart, injurytype, severity, ai_key, injury_key from ai_injur where ai_key = "
        If oAI.GSel1.DataGrid.CurrentRowIndex < 0 Then
            If dsAI.Tables(0).Rows.Count > 0 Then
                tq = tq + dsAI.Tables(0).Rows(0)(19).ToString.Trim
            Else
                tq = tq + "0"
            End If
        Else
            tq = tq + dsAI.Tables(0).Rows(oAI.GSel1.DataGrid.CurrentRowIndex)(19).ToString.Trim
        End If
        Try
            AI_InjurCmd.CommandText = tq
            daAI_Injur.SelectCommand = AI_InjurCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daAI_Injur)
            daAI_Injur.Fill(dsAI_Injur, "AI_Injur")
            daAI_Injur.InsertCommand = cb.GetInsertCommand()
            daAI_Injur.UpdateCommand = cb.GetUpdateCommand()
            daAI_Injur.DeleteCommand = cb.GetDeleteCommand()
        Catch ex As Exception
            MsgBox("Error: Unable to access AI_Injur table for Client_key = " & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select AI_Injur")
        End Try
    End Sub
    Private Sub StartPictureTransaction()
        GetPictureConnection()
        PictureTrans = PictureConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        PictureCmd.Transaction = PictureTrans
        PictureTransCommitted = False

    End Sub
    Private Sub LoadPictures()
        If PictureTransCommitted Then
            StartPictureTransaction()
        End If
        Dim tq As String = ""
        tq = "select picture,description,ai_key,picture_key from pictures where eventlog_key="
        If oAI.GSel1.DataGrid.CurrentRowIndex < 0 Then
            If dsAI.Tables(0).Rows.Count > 0 Then
                tq = tq + dsAI.Tables(0).Rows(0)(19).ToString.Trim
            Else
                tq = tq + "0"
            End If
        Else
            tq = tq + dsAI.Tables(0).Rows(oAI.GSel1.DataGrid.CurrentRowIndex)(19).ToString.Trim
        End If
        Try
            PictureCmd.CommandText = tq
            daPicture.SelectCommand = PictureCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daPicture)
            daPicture.Fill(dsPicture, "Picture")
            daPicture.InsertCommand = cb.GetInsertCommand()
            daPicture.UpdateCommand = cb.GetUpdateCommand()
            daPicture.DeleteCommand = cb.GetDeleteCommand()
        Catch ex As Exception
            Dim keystr As String = ""
            If oAI.GSel1.DataGrid.CurrentRowIndex < 0 Then
                keystr = "0"
            Else
                keystr = dsAI.Tables(0).Rows(oAI.GSel1.DataGrid.CurrentRowIndex)(18).ToString.Trim
            End If
            MsgBox("Error: Unable to access Pictures table for EventLog_key = " & keystr & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Pictures")
        End Try

    End Sub
    Private Sub LoadAIrays()
        Dim RayConn As New OdbcConnection(strconn)
        Dim RayCmd As New OdbcCommand
        Dim daRay As New OdbcDataAdapter
        Dim dsRay As New DataSet
        Dim kounter As Integer
        RayConn.Open()
        RayCmd = RayConn.CreateCommand
        'AI_Injur_Bodypart(0)
        RayCmd.CommandText = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'AI_INJUR.BODYPART' order by ordr"
        daRay.SelectCommand = RayCmd
        Try
            daRay.Fill(dsRay, "bodypart")
            If dsRay.Tables("bodypart").Rows.Count > 0 Then
                ReDim AI_Injur_Bodypart(dsRay.Tables("bodypart").Rows.Count - 1)
                Dim RayRow As DataRow
                kounter = 0
                For Each RayRow In dsRay.Tables("bodypart").Rows
                    AI_Injur_Bodypart(kounter) = RayRow("item").trim
                    kounter = kounter + 1
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to select from piklist where fieldd = AI_INJUR.BODYPART  : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Piklist")
        End Try
        'AI_Injur_Injury(0)
        RayCmd.CommandText = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'AI_INJUR.INJURYTYPE' order by ordr"
        daRay.SelectCommand = RayCmd
        Try
            daRay.Fill(dsRay, "injury")
            If dsRay.Tables("injury").Rows.Count > 0 Then
                ReDim AI_Injur_Injury(dsRay.Tables("injury").Rows.Count - 1)
                Dim RayRow As DataRow
                kounter = 0
                For Each RayRow In dsRay.Tables("injury").Rows
                    AI_Injur_Injury(kounter) = RayRow("item").trim
                    kounter = kounter + 1
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to select from piklist where fieldd = AI_INJUR.INJURYTYPE  : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Piklist")
        End Try
        'AI_Injur_Severity(0)
        RayCmd.CommandText = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'AI_INJUR.SEVERITY' order by ordr"
        daRay.SelectCommand = RayCmd
        Try
            daRay.Fill(dsRay, "severity")
            If dsRay.Tables("severity").Rows.Count > 0 Then
                ReDim AI_Injur_Severity(dsRay.Tables("severity").Rows.Count - 1)
                Dim RayRow As DataRow
                kounter = 0
                For Each RayRow In dsRay.Tables("severity").Rows
                    AI_Injur_Severity(kounter) = RayRow("item").trim
                    kounter = kounter + 1
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to select from piklist where fieldd = AI_INJUR.SEVERITY  : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Piklist")
        End Try
        'AI_LivUnit(0)
        RayCmd.CommandText = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'AI.LIVINGUNIT' order by ordr"
        daRay.SelectCommand = RayCmd
        Try
            daRay.Fill(dsRay, "livunit")
            If dsRay.Tables("livunit").Rows.Count > 0 Then
                ReDim AI_LivUnit(dsRay.Tables("livunit").Rows.Count - 1)
                Dim RayRow As DataRow
                kounter = 0
                For Each RayRow In dsRay.Tables("livunit").Rows
                    AI_LivUnit(kounter) = RayRow("item").trim
                    kounter = kounter + 1
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to select from piklist where fieldd = AI.LIVINGUNIT  : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Piklist")
        End Try
        'AI_Nature(0)
        RayCmd.CommandText = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'AI.NATURE' order by ordr"
        daRay.SelectCommand = RayCmd
        Try
            daRay.Fill(dsRay, "nature")
            If dsRay.Tables("nature").Rows.Count > 0 Then
                ReDim AI_Nature(dsRay.Tables("nature").Rows.Count - 1)
                Dim RayRow As DataRow
                kounter = 0
                For Each RayRow In dsRay.Tables("nature").Rows
                    AI_Nature(kounter) = RayRow("item").trim
                    kounter = kounter + 1
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to select from piklist where fieldd = AI.NATURE  : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Piklist")
        End Try
        'select location, longtitle, htb, fieldd, item from piklist where fieldd = 'AI.DOCTOR' order by ordr
        ' 2. place, AI_Place
        RayCmd.CommandText = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'AI.PLACE' order by ordr"
        daRay.SelectCommand = RayCmd
        Try
            daRay.Fill(dsRay, "place")
            If dsRay.Tables("place").Rows.Count > 0 Then
                ReDim AI_Place(dsRay.Tables("place").Rows.Count - 1)
                Dim RayRow As DataRow
                kounter = 0
                For Each RayRow In dsRay.Tables("place").Rows
                    AI_Place(kounter) = RayRow("item").trim
                    kounter = kounter + 1
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to select from piklist where fieldd = AI.PLACE  : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Piklist")
        End Try
        ' 9. nurse, AI_Nurse
        RayCmd.CommandText = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'AI.NURSE' order by ordr"
        daRay.SelectCommand = RayCmd
        Try
            daRay.Fill(dsRay, "nurse")
            If dsRay.Tables("nurse").Rows.Count > 0 Then
                ReDim AI_Nurse(dsRay.Tables("nurse").Rows.Count - 1)
                Dim RayRow As DataRow
                kounter = 0
                For Each RayRow In dsRay.Tables("nurse").Rows
                    AI_Nurse(kounter) = RayRow("item").trim
                    kounter = kounter + 1
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to select from piklist where fieldd = AI.NURSE  : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Piklist")
        End Try
        '10. doctor, AI_Doctor
        RayCmd.CommandText = "select location, longtitle, htb, fieldd, item from piklist where fieldd = 'AI.DOCTOR' order by ordr"
        daRay.SelectCommand = RayCmd
        Try
            daRay.Fill(dsRay, "doctor")
            If dsRay.Tables("doctor").Rows.Count > 0 Then
                ReDim AI_Doctor(dsRay.Tables("doctor").Rows.Count - 1)
                Dim RayRow As DataRow
                kounter = 0
                For Each RayRow In dsRay.Tables("doctor").Rows
                    AI_Doctor(kounter) = RayRow("item").trim
                    kounter = kounter + 1
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to select from piklist where fieldd = AI.DOCTOR  : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Piklist")
        End Try


    End Sub
    Private Function GetAIConnection()
        Try
            AIConnection.Open()
            AICmd = AIConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return AIConnection
    End Function
    Private Function GetAI_InjurConnection()
        Try
            AI_InjurConnection.Open()
            AI_InjurCmd = AI_InjurConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return AI_InjurConnection
    End Function
    Private Function GetPictureConnection()
        Try
            PictureConnection.Open()
            PictureCmd = PictureConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return PictureConnection
    End Function
    Friend Sub ActionOn_Gsel3_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        '0. picture,
        '1. description,
        '2. ai_key,
        '3. picture_key
        Dim ms As New MemoryStream
        'ms.Write(rowPicture("PICTURE"), 0, rowCli("PICTURE").Length)
        Dim dex As Integer = -1

        With oAI
            If .GSel3.DataGrid.CurrentRowIndex >= 0 Then
                dex = .GSel3.DataGrid.CurrentRowIndex
            Else
                If dsPicture.Tables(0).Rows.Count > 0 Then
                    dex = 0
                End If
            End If
            If dex >= 0 Then
                ms.Write(dsPicture.Tables(0).Rows(dex)(0), 0, dsPicture.Tables(0).Rows(dex)(0).length)
                Dim imager As New Bitmap(ms)
                .PictureBox1.Width = OrigPicBoxWidth
                .PictureBox1.Height = OrigPicBoxHeight
                ms.Close()
                Dim ImageAspect As Double
                Dim BoxAspect As Double
                ImageAspect = (imager.PhysicalDimension.Height / imager.PhysicalDimension.Width)
                BoxAspect = (.PictureBox1.Height / .PictureBox1.Width)
                If ImageAspect > BoxAspect Then
                    .PictureBox1.Width = .PictureBox1.Width * BoxAspect / ImageAspect
                Else
                    .PictureBox1.Height = .PictureBox1.Height * ImageAspect / BoxAspect
                End If
                .PictureBox1.Image = imager
            Else
                .PictureBox1.Image = Nothing
            End If
            '.gCustom.Enabled = permitted("Clients", "UPDATE") And Not dsCli.Tables("Clients").Rows(.DataGrid1.CurrentRowIndex)(4)

        End With 'oAI
    End Sub 'ActionOnDataGrid3_CurrentCellChanged

    Friend Sub ActionOn_Gsel3_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAI
            .GSel3.gInsert.Visible = False
            .GSel3.gEdit.Visible = False
            .GSel3.gDelete.Visible = False
            .GSel3.gOK.Visible = True
            .GSel3.gCancel.Visible = True
            Try
                .BindingContext(dsPicture.Tables(0)).EndCurrentEdit()
                .BindingContext(dsPicture.Tables(0)).Position = .BindingContext(dsPicture.Tables(0)).Count - 1
                .BindingContext(dsPicture.Tables(0)).AddNew()
                .BindingContext(dsPicture.Tables(0)).Position = .BindingContext(dsPicture.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsPicture.Tables(0)).Position
                dsPicture.Tables(0).Rows(NewRowDex)(0) = ""
                dsPicture.Tables(0).Rows(NewRowDex)(1) = ""
                dsPicture.Tables(0).Rows(NewRowDex)(2) = dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(19)
                dsPicture.Tables(0).Rows(NewRowDex)(3) = GetaKey("Pictures")
                .GSel3.DataGrid.CurrentRowIndex = .BindingContext(dsPicture.Tables(0)).Count - 1
                .GSel3.DataGrid.Refresh()
                .Refresh()
                'dsPicture.Tables(0).Rows(.DataGrid3.CurrentRowIndex)(3) = GetaKey("Pictures")
            Catch ex As Exception

            End Try
            .GSel3.DataGrid.ReadOnly = False
            .GSel3.DataGrid.AllowNavigation = False
            Dim openFileDialog1 As New OpenFileDialog

            openFileDialog1.InitialDirectory = "c:\"
            openFileDialog1.Filter = "JPEG files (*.jpg)|*.jpg|GIF files (*.gif)|*.gif|All files (*.*)|*.*"


            'Dim DlgOpenFile As New OpenFileDialog
            'DlgOpenFile.ShowReadOnly = True
            '0. picture,
            '1. description,
            '2. eventlog_key,
            '3. picture_key

            If openFileDialog1.ShowDialog() = DialogResult.OK Then

                Dim Path As String = openFileDialog1.FileName
                Dim pfInfo As New FileInfo(Path)
                Dim pfLength As Integer = pfInfo.Length
                Dim reader As New BinaryReader(New FileStream(Path, System.IO.FileMode.Open, _
                        System.IO.FileAccess.Read))
                dsPicture.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex)(0) = reader.ReadBytes(pfLength)
                Dim ms As New MemoryStream
                .PictureBox1.Width = OrigPicBoxWidth
                .PictureBox1.Height = OrigPicBoxHeight
                ms.Write(dsPicture.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex)(0), 0, dsPicture.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex)(0).length)
                Dim imager As New Bitmap(ms)
                ms.Close()
                Dim ImageAspect As Double
                Dim BoxAspect As Double
                ImageAspect = (imager.PhysicalDimension.Height / imager.PhysicalDimension.Width)
                BoxAspect = (.PictureBox1.Height / .PictureBox1.Width)
                If ImageAspect > BoxAspect Then
                    .PictureBox1.Width = .PictureBox1.Width * BoxAspect / ImageAspect
                Else
                    .PictureBox1.Height = .PictureBox1.Height * ImageAspect / BoxAspect
                End If
                .PictureBox1.Image = imager
            Else
                ActionOn_Gsel3_Cancel_Click(sender, e)

            End If
            .GSel3.DataGrid.Focus()

        End With 'oAI
    End Sub 'ActionOng3Insert_Click

    Friend Sub ActionOn_Gsel3_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        enabler(True, "Pictures")

        With oAI
            .GSel3.gInsert.Visible = False
            .GSel3.gEdit.Visible = False
            .GSel3.gDelete.Visible = False
            .GSel3.gOK.Visible = True
            .GSel3.gCancel.Visible = True
            .GSel3.DataGrid.ReadOnly = False
            .GSel3.DataGrid.AllowNavigation = False

        End With 'oAI
    End Sub 'ActionOng3Edit_Click

    Friend Sub ActionOn_Gsel3_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAI
            .BindingContext(dsPicture.Tables(0)).RemoveAt(.GSel3.DataGrid.CurrentRowIndex)
            dsPicture.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).EndEdit()
            daPicture.Update(dsPicture.Tables(0))

        End With 'oAI
    End Sub 'ActionONg3Delete_Click

    Friend Sub ActionOn_Gsel3_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAI
            .GSel3.gInsert.Visible = True
            .GSel3.gEdit.Visible = True
            .GSel3.gDelete.Visible = True
            .GSel3.gOK.Visible = False
            .GSel3.gCancel.Visible = False
            dsPicture.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).EndEdit()
            Try
                daPicture.Update(dsPicture.Tables(0))
            Catch ex As Exception
                MsgBox("Error!  Unable to store Picture! : " & ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel3.DataGrid.DataSource, .GSel3.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel3.DataGrid.Refresh()
            .GSel3.DataGrid.ReadOnly = True
            .GSel3.DataGrid.AllowNavigation = True
            .GSel3.DataGrid.Enabled = True

        End With 'oAI
        enabler(False, "All")

    End Sub 'ActionOng3Ok_Click

    Friend Sub ActionOn_Gsel3_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAI
            .GSel3.gInsert.Visible = True
            .GSel3.gEdit.Visible = True
            .GSel3.gDelete.Visible = True
            .GSel3.gOK.Visible = False
            .GSel3.gCancel.Visible = False
            .BindingContext(dsPicture.Tables(0)).CancelCurrentEdit()
            dsPicture.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsPicture.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                If .GSel3.DataGrid.CurrentRowIndex >= 0 Then
                    .BindingContext(dsPicture.Tables(0)).RemoveAt(.GSel3.DataGrid.CurrentRowIndex)
                End If
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel3.DataGrid.DataSource, .GSel3.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel3.DataGrid.Refresh()
            .GSel3.DataGrid.ReadOnly = True
            .GSel3.DataGrid.AllowNavigation = True
            .GSel3.DataGrid.Enabled = True

        End With 'oAI
        enabler(False, "All")

    End Sub 'ActionOng3Cancel_Click
    Private Sub enabler(ByRef param As Boolean, ByRef WhichOne As String)
        Dim ctrl As Control
        Dim childCtrl As Control
        With oAI
            If WhichOne = "AI" Then
                .ComboBox1.Enabled = param
                .ComboBox2.Enabled = param
                .ComboBox3.Enabled = param
                .HTextBox1.Enabled = param
                .HTextBox2.Enabled = param
                .HTextBox3.Enabled = param
                .HTextBox4.Enabled = param
                .HTextBox5.Enabled = param
                .HTextBox6.Enabled = param
                .HTextBox7.Enabled = param
                .CheckBox1.Enabled = param
                .CheckBox2.Enabled = param
                If param Then
                    .TextBox1.ReadOnly = False
                    .TextBox1.BackColor = ActiveBackColor
                    .TextBox1.ForeColor = ActiveForeColor
                    .TextBox2.ReadOnly = False
                    .TextBox2.BackColor = ActiveBackColor
                    .TextBox2.ForeColor = ActiveForeColor
                    .GSel1.DataGrid.ReadOnly = True
                    .GSel1.DataGrid.AllowNavigation = True
                    For Each ctrl In .GSel1.DataGrid.Controls
                        ctrl.Enabled = param
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = param
                            Next
                        End If
                        ctrl.BackColor = ActiveBackColor
                        ctrl.ForeColor = ActiveForeColor
                    Next
                Else
                    .TextBox1.ReadOnly = True
                    .TextBox1.BackColor = DisabledBackColor
                    .TextBox1.ForeColor = DisabledForeColor
                    .TextBox2.ReadOnly = True
                    .TextBox2.BackColor = DisabledBackColor
                    .TextBox2.ForeColor = DisabledForeColor
                    .GSel1.DataGrid.ReadOnly = False
                    .GSel1.DataGrid.AllowNavigation = False
                    For Each ctrl In .GSel1.DataGrid.Controls
                        ctrl.Enabled = False
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = False
                            Next
                        End If
                        ctrl.BackColor = DisabledBackColor
                        ctrl.ForeColor = DisabledForeColor
                    Next
                End If
            ElseIf WhichOne = "Injury" Then
                If param Then
                    For Each ctrl In .GSel2.DataGrid.Controls
                        ctrl.Enabled = param
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = param
                            Next
                        End If
                        ctrl.BackColor = ActiveBackColor
                        ctrl.ForeColor = ActiveForeColor
                    Next
                Else
                    For Each ctrl In .GSel2.DataGrid.Controls
                        ctrl.Enabled = False
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = False
                            Next
                        End If
                        ctrl.BackColor = DisabledBackColor
                        ctrl.ForeColor = DisabledForeColor
                    Next
                End If
            ElseIf WhichOne = "Pictures" Then
                If param Then
                    For Each ctrl In .GSel3.DataGrid.Controls
                        ctrl.Enabled = param
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = param
                            Next
                        End If
                        ctrl.BackColor = ActiveBackColor
                        ctrl.ForeColor = ActiveForeColor
                    Next
                Else
                    For Each ctrl In .GSel3.DataGrid.Controls
                        ctrl.Enabled = False
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = False
                            Next
                        End If
                        ctrl.BackColor = DisabledBackColor
                        ctrl.ForeColor = DisabledForeColor
                    Next
                End If
            Else
                .ComboBox1.Enabled = param
                .ComboBox2.Enabled = param
                .ComboBox3.Enabled = param
                .HTextBox1.Enabled = param
                .HTextBox2.Enabled = param
                .HTextBox3.Enabled = param
                .HTextBox4.Enabled = param
                .HTextBox5.Enabled = param
                .HTextBox6.Enabled = param
                .HTextBox7.Enabled = param
                .CheckBox1.Enabled = param
                .CheckBox2.Enabled = param
                If param Then
                    .TextBox1.ReadOnly = False
                    .TextBox1.BackColor = ActiveBackColor
                    .TextBox1.ForeColor = ActiveForeColor
                    .TextBox2.ReadOnly = False
                    .TextBox2.BackColor = ActiveBackColor
                    .TextBox2.ForeColor = ActiveForeColor
                    .GSel1.DataGrid.ReadOnly = True
                    .GSel1.DataGrid.AllowNavigation = True
                    For Each ctrl In .GSel1.DataGrid.Controls
                        ctrl.Enabled = param
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = param
                            Next
                        End If
                        ctrl.BackColor = ActiveBackColor
                        ctrl.ForeColor = ActiveForeColor
                    Next
                Else
                    .TextBox1.ReadOnly = True
                    .TextBox1.BackColor = DisabledBackColor
                    .TextBox1.ForeColor = DisabledForeColor
                    .TextBox2.ReadOnly = True
                    .TextBox2.BackColor = DisabledBackColor
                    .TextBox2.ForeColor = DisabledForeColor
                    .GSel1.DataGrid.ReadOnly = False
                    .GSel1.DataGrid.AllowNavigation = False
                    For Each ctrl In .GSel1.DataGrid.Controls
                        ctrl.Enabled = False
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = False
                            Next
                        End If
                        ctrl.BackColor = DisabledBackColor
                        ctrl.ForeColor = DisabledForeColor
                    Next
                End If
                If param Then
                    For Each ctrl In .GSel2.DataGrid.Controls
                        ctrl.Enabled = param
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = param
                            Next
                        End If
                        ctrl.BackColor = ActiveBackColor
                        ctrl.ForeColor = ActiveForeColor
                    Next
                Else
                    For Each ctrl In .GSel2.DataGrid.Controls
                        ctrl.Enabled = False
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = False
                            Next
                        End If
                        ctrl.BackColor = DisabledBackColor
                        ctrl.ForeColor = DisabledForeColor
                    Next
                End If
                If param Then
                    For Each ctrl In .GSel3.DataGrid.Controls
                        ctrl.Enabled = param
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = param
                            Next
                        End If
                        ctrl.BackColor = ActiveBackColor
                        ctrl.ForeColor = ActiveForeColor
                    Next
                Else
                    For Each ctrl In .GSel3.DataGrid.Controls
                        ctrl.Enabled = False
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = False
                            Next
                        End If
                        ctrl.BackColor = DisabledBackColor
                        ctrl.ForeColor = DisabledForeColor
                    Next
                End If
            End If
        End With 'oAI
    End Sub

    Friend Sub ActionOn_Gsel1_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oAI
            .BindingContext(dsAI_Injur.Tables(0)).EndCurrentEdit()
            daAI_Injur.Update(dsAI_Injur.Tables(0))
            dsAI_Injur.Clear()
            LoadInjur()
            .BindingContext(dsPicture.Tables(0)).EndCurrentEdit()
            daPicture.Update(dsPicture.Tables(0))
            dsPicture.Clear()
            LoadPictures()
            Dim ctrl As Control
            Dim z As Integer

            For Each ctrl In .GSel1.DataGrid.Controls
                If ctrl.Name = "Livunit" Then
                    For z = 0 To AI_LivUnit.GetUpperBound(0)
                        If dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(0).tolower = AI_LivUnit(z).ToLower Then
                            DirectCast(ctrl, ComboBox).SelectedIndex = z
                            Exit For
                        End If
                    Next
                End If
                If ctrl.Name = "Nature" Then
                    For z = 0 To AI_Nature.GetUpperBound(0)
                        If dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(1).tolower = AI_Nature(z).ToLower Then
                            DirectCast(ctrl, ComboBox).SelectedIndex = z
                            Exit For
                        End If
                    Next
                End If
            Next
            For Each ctrl In .GSel2.DataGrid.Controls
                If ctrl.Name = "GoalPrio" Then
                    For z = 0 To AI_Injur_Bodypart.GetUpperBound(0)
                        If dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(0).tolower = AI_Injur_Bodypart(z).ToLower Then
                            DirectCast(ctrl, ComboBox).SelectedIndex = z
                            Exit For
                        End If
                    Next
                End If
                If ctrl.Name = "GoalPrio" Then
                    For z = 0 To AI_Injur_Injury.GetUpperBound(0)
                        If dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).tolower = AI_Injur_Injury(z).ToLower Then
                            DirectCast(ctrl, ComboBox).SelectedIndex = z
                            Exit For
                        End If
                    Next
                End If
                If ctrl.Name = "GoalPrio" Then
                    For z = 0 To AI_Injur_Severity.GetUpperBound(0)
                        If dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(2).tolower = AI_Injur_Severity(z).ToLower Then
                            DirectCast(ctrl, ComboBox).SelectedIndex = z
                            Exit For
                        End If
                    Next
                End If
            Next

        End With 'oAI
    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Friend Sub ActionOn_Gsel2_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim ctrl As Control
        Dim z As Integer

        With oAI
            For Each ctrl In .GSel2.DataGrid.Controls
                If ctrl.Name = "GoalPrio" Then
                    For z = 0 To AI_Injur_Bodypart.GetUpperBound(0)
                        If dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(0).tolower = AI_Injur_Bodypart(z).ToLower Then
                            DirectCast(ctrl, ComboBox).SelectedIndex = z
                            Exit For
                        End If
                    Next
                End If
                If ctrl.Name = "GoalPrio" Then
                    For z = 0 To AI_Injur_Injury.GetUpperBound(0)
                        If dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1).tolower = AI_Injur_Injury(z).ToLower Then
                            DirectCast(ctrl, ComboBox).SelectedIndex = z
                            Exit For
                        End If
                    Next
                End If
                If ctrl.Name = "GoalPrio" Then
                    For z = 0 To AI_Injur_Severity.GetUpperBound(0)
                        If dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(2).tolower = AI_Injur_Severity(z).ToLower Then
                            DirectCast(ctrl, ComboBox).SelectedIndex = z
                            Exit For
                        End If
                    Next
                End If
            Next

        End With 'oAI
    End Sub 'ActionOnDataGrid2_CurrentCellChanged
    Friend Sub ActionOn_HTextBox7_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oAI
            TextToCheck = .HTextBox7.Text
            ControlBeingChecked = .HTextBox7
            .btnSpellChkr.Enabled = True

        End With 'oAI
    End Sub 'ActionOnHTextBox7_GotFocus

    Friend Sub ActionOn_TextBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oAI
            TextToCheck = .TextBox1.Text
            ControlBeingChecked = .TextBox1
            oAI.btnSpellChkr.Enabled = True

        End With 'oAI
    End Sub 'ActionOnTextBox1_GotFocus

    Friend Sub ActionOn_TextBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oAI
            TextToCheck = .TextBox2.Text
            ControlBeingChecked = .TextBox2
            oAI.btnSpellChkr.Enabled = True

        End With 'oAI
    End Sub 'ActionOnTextBox2_GotFocus

    Friend Sub ActionOn_CheckBox1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAI
            If .CheckBox1.Checked Then
                dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(11) = 1
            Else
                dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(11) = 0
            End If

        End With 'oAI
    End Sub 'ActionOnCheckBox1_CheckedChanged

    Friend Sub ActionOn_CheckBox2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAI
            If .CheckBox2.Checked Then
                dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(12) = 1
            Else
                dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(12) = 0
            End If

        End With 'oAI
    End Sub 'ActionOnCheckBox2_CheckedChanged

    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        inedit = 0
        With oAI
            .GSel1.DataGrid.ReadOnly = False
            Try
                .BindingContext(dsAI.Tables(0)).EndCurrentEdit()
                .BindingContext(dsAI.Tables(0)).Position = .BindingContext(dsAI.Tables(0)).Count - 1
                .BindingContext(dsAI.Tables(0)).AddNew()
                .BindingContext(dsAI.Tables(0)).Position = .BindingContext(dsAI.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsAI.Tables(0)).Position
                dsAI.Tables(0).Rows(NewRowDex)(0) = "" ' 0. Location, 
                dsAI.Tables(0).Rows(NewRowDex)(1) = "" ' 1. nature, 
                dsAI.Tables(0).Rows(NewRowDex)(2) = "" ' 2. place, AI_Place
                dsAI.Tables(0).Rows(NewRowDex)(3) = "" ' 3. aggfirst, 
                dsAI.Tables(0).Rows(NewRowDex)(4) = "" ' 4. agglast, 
                dsAI.Tables(0).Rows(NewRowDex)(5) = "" ' 5. repobyfirs, 
                dsAI.Tables(0).Rows(NewRowDex)(6) = "" ' 6. repobylast, 
                dsAI.Tables(0).Rows(NewRowDex)(7) = "" ' 7. witfirst, 
                dsAI.Tables(0).Rows(NewRowDex)(8) = "" ' 8. witlast, 
                dsAI.Tables(0).Rows(NewRowDex)(9) = "" ' 9. nurse, AI_Nurse
                dsAI.Tables(0).Rows(NewRowDex)(10) = "" '10. doctor, AI_Doctor
                dsAI.Tables(0).Rows(NewRowDex)(11) = 0 '11. toldadvoca,
                dsAI.Tables(0).Rows(NewRowDex)(12) = 0 '12. toldparent,
                dsAI.Tables(0).Rows(NewRowDex)(13) = "" '13. account,
                dsAI.Tables(0).Rows(NewRowDex)(14) = "" '14. response,
                dsAI.Tables(0).Rows(NewRowDex)(15) = "" '15. sublocatio,
                dsAI.Tables(0).Rows(NewRowDex)(16) = Now '16. ddate,
                dsAI.Tables(0).Rows(NewRowDex)(17) = Now '17. t_time,
                dsAI.Tables(0).Rows(NewRowDex)(18) = openclikey  '18. client_key,
                dsAI.Tables(0).Rows(NewRowDex)(19) = GetaKey("AI") '19. ai_key

                .GSel1.DataGrid.Refresh()
                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsAI.Tables(0)).Count - 1
                .Refresh()
                '.Text1.Focus()
            Catch ex As Exception
                MsgBox("ERROR:  Unable to Insert at this time! " & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
            End Try
            enabler(True, "AI")
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gDelete.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True

        End With 'oAI
    End Sub 'ActionOng1Insert_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAI
            dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            enabler(True, "AI")
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.Enabled = False
            inedit = 1
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gDelete.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True

        End With 'oAI
    End Sub 'ActionOng1Edit_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAI
            .BindingContext(dsAI.Tables(0)).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daAI.Update(dsAI.Tables(0))

        End With 'oAI
    End Sub 'ActionOng1Delete_Click

    Friend Sub ActionOn_Gsel1_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAI
            'dsai.Tables(0).Rows(me.DataGrid1.CurrentRowIndex)(17) = #01/01/1900 00.00.00:000# or _
            If dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(16) = #1/1/1900# Or _
               dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(0) = "" Or _
               dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(1) = "" Then
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("The Date,Time, Location and Nature fields must be filled out" + Chr(13) + "in order to insert this record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon insert.", MsgBoxStyle.Information + MsgBoxStyle.OkCancel)
                If usersaid = MsgBoxResult.Cancel Then
                    ActionOn_Gsel1_Cancel_Click(sender, e)
                End If
            Else
                dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                daAI.Update(dsAI.Tables(0))
                enabler(False, "All")
                .GSel1.gInsert.Visible = True
                .GSel1.gEdit.Visible = True
                .GSel1.gDelete.Visible = True
                .GSel1.gOK.Visible = False
                .GSel1.gCancel.Visible = False
                .GSel1.DataGrid.ReadOnly = True
                .GSel1.DataGrid.AllowNavigation = True
                .GSel1.DataGrid.Enabled = True
                .GSel2.DataGrid.ReadOnly = True
                .GSel2.DataGrid.AllowNavigation = True
                .GSel2.DataGrid.Enabled = True
                .GSel3.DataGrid.ReadOnly = True
                .GSel3.DataGrid.AllowNavigation = True
                .GSel3.DataGrid.Enabled = True
            End If

        End With 'oAI
    End Sub 'ActionOng1Ok_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAI
            .BindingContext(dsAI.Tables(0)).CancelCurrentEdit()
            dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsAI.Tables(0)).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gDelete.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            enabler(False, "All")
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
            .GSel3.DataGrid.ReadOnly = True
            .GSel3.DataGrid.AllowNavigation = True
            .GSel3.DataGrid.Enabled = True

        End With 'oAI
    End Sub 'ActionOng1Cancel_Click

    Friend Sub ActionOn_Gsel2_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        '0. bodypart, 
        '1. injurytype, 
        '2. severity, 
        '3. ai_key 
        '4. injury_key 

        inedit = 0
        With oAI
            .GSel2.DataGrid.ReadOnly = False
            Try
                .BindingContext(dsAI_Injur.Tables(0)).EndCurrentEdit()
                .BindingContext(dsAI_Injur.Tables(0)).Position = .BindingContext(dsAI_Injur.Tables(0)).Count - 1
                .BindingContext(dsAI_Injur.Tables(0)).AddNew()
                .BindingContext(dsAI_Injur.Tables(0)).Position = .BindingContext(dsAI_Injur.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsAI_Injur.Tables(0)).Position
                dsAI_Injur.Tables(0).Rows(NewRowDex)(0) = "" ' 0. bodypart, 
                dsAI_Injur.Tables(0).Rows(NewRowDex)(1) = "" ' 1. injurytype, 
                dsAI_Injur.Tables(0).Rows(NewRowDex)(2) = "" ' 2. severity
                dsAI_Injur.Tables(0).Rows(NewRowDex)(3) = dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(19)
                dsAI_Injur.Tables(0).Rows(NewRowDex)(4) = GetaKey("AI_Injur") '4. injury_key

                .GSel2.DataGrid.Refresh()
                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsAI_Injur.Tables(0)).Count - 1
                .Refresh()
                '.Text1.Focus()
            Catch ex As Exception
                MsgBox("ERROR:  Unable to Insert at this time! " & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly)
            End Try
            enabler(True, "AI_Injur")
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = True
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gDelete.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oAI

    End Sub 'ActionOng2Insert_Click

    Friend Sub ActionOn_Gsel2_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAI
            dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).BeginEdit()
            enabler(True, "AI_Injur")
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = True
            .GSel1.DataGrid.Enabled = False
            inedit = 1
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gDelete.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True

        End With 'oAI
    End Sub 'ActionOng2Edit_Click

    Friend Sub ActionOn_Gsel2_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAI
            .BindingContext(dsAI_Injur.Tables(0)).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
            daAI_Injur.Update(dsAI_Injur.Tables(0))

        End With 'oAI
    End Sub 'ActionOng2Delete_Click

    Friend Sub ActionOn_Gsel2_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        '0. bodypart, 
        '1. injurytype, 
        '2. severity, 
        '3. ai_key 
        '4. injury_key 

        With oAI
            If dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(0) = "" And _
               dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(1) = "" And _
               dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(2) = "" Then
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("We cannot add a blank record.  Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Information + MsgBoxStyle.OkCancel)
                If usersaid = MsgBoxResult.Cancel Then
                    ActionOn_Gsel2_Cancel_Click(sender, e)
                End If
            Else
                dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                daAI_Injur.Update(dsAI_Injur.Tables(0))
                enabler(False, "All")
                .GSel2.gInsert.Visible = True
                .GSel2.gEdit.Visible = True
                .GSel2.gDelete.Visible = True
                .GSel2.gOK.Visible = False
                .GSel2.gCancel.Visible = False
                .GSel1.DataGrid.ReadOnly = True
                .GSel1.DataGrid.AllowNavigation = True
                .GSel1.DataGrid.Enabled = True
                .GSel2.DataGrid.ReadOnly = True
                .GSel2.DataGrid.AllowNavigation = True
                .GSel2.DataGrid.Enabled = True
                .GSel3.DataGrid.ReadOnly = True
                .GSel3.DataGrid.AllowNavigation = True
                .GSel3.DataGrid.Enabled = True
            End If

        End With 'oAI
    End Sub 'ActionOng2OK_Click

    Friend Sub ActionOn_Gsel2_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oAI
            .BindingContext(dsAI_Injur.Tables(0)).CancelCurrentEdit()
            dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsAI_Injur.Tables(0)).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gDelete.Visible = True
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
            enabler(False, "All")
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
            .GSel3.DataGrid.ReadOnly = True
            .GSel3.DataGrid.AllowNavigation = True
            .GSel3.DataGrid.Enabled = True

        End With 'oAI
    End Sub 'ActionOng2Cancel_Click
    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            With oAI
                .BindingContext(dsAI.Tables(0)).EndCurrentEdit()
                .BindingContext(dsAI_Injur.Tables(0)).EndCurrentEdit()
                .BindingContext(dsPicture.Tables(0)).EndCurrentEdit()

            End With 'oAI
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)

        End Try
        Try
            AITrans.Commit()
            AI_InjurTrans.Commit()
            PictureTrans.Commit()

        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)

        End Try

        dsAI.Clear()
        dsAI.Dispose()
        dsAI = Nothing
        daAI.Dispose()
        daAI = Nothing
        dsAI_Injur.Clear()
        dsAI_Injur.Dispose()
        dsAI_Injur = Nothing
        daAI_Injur.Dispose()
        daAI_Injur = Nothing
        dsPicture.Clear()
        dsPicture.Dispose()
        dsPicture = Nothing
        daPicture.Dispose()
        daPicture = Nothing

    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Apply_Click()

        With oAI
            Try
                .BindingContext(dsAI.Tables(0)).EndCurrentEdit()
                .BindingContext(dsAI_Injur.Tables(0)).EndCurrentEdit()
                .BindingContext(dsPicture.Tables(0)).EndCurrentEdit()
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                AITrans.Commit()
                AI_InjurTrans.Commit()
                PictureTrans.Commit()
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            If .GSel1.DataGrid.CurrentRowIndex >= 0 Then
                dsAI.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()
            End If
            If .GSel2.DataGrid.CurrentRowIndex >= 0 Then
                dsAI_Injur.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).AcceptChanges()
            End If
            If .GSel3.DataGrid.CurrentRowIndex >= 0 Then
                dsPicture.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).AcceptChanges()
            End If
            dropconn(AIConnection)
            dropconn(AI_InjurConnection)
            dropconn(PictureConnection)
            AITransCommitted = True
            AI_InjurTransCommitted = True
            PictureTransCommitted = True
            dsAI.Clear()
            dsAI_Injur.Clear()
            dsPicture.Clear()
            LoadAI()
            LoadInjur()
            LoadPictures()

        End With 'oAI
    End Sub 'ActionOnFormApply_Click

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        AITrans.Rollback()
        AI_InjurTrans.Rollback()
        PictureTrans.Rollback()
        dsAI.Clear()
        dsAI.Dispose()
        dsAI = Nothing
        daAI.Dispose()
        daAI = Nothing
        dsAI_Injur.Clear()
        dsAI_Injur.Dispose()
        dsAI_Injur = Nothing
        daAI_Injur.Dispose()
        daAI_Injur = Nothing
        dsPicture.Clear()
        dsPicture.Dispose()
        dsPicture = Nothing
        daPicture.Dispose()
        daPicture = Nothing

    End Sub 'ActionOnCancelClick

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oAI.btnSpellChkr.Enabled = False

    End Sub
End Class
