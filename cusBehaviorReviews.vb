Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorReviews

    Friend origHeight As Integer
    Friend origWidth As Integer
    Friend MouseIsDown = 0
    Friend ratio As Double
    Friend mon_begins, mon_ending As Date
    Friend ReviewType As String
    Friend FullReview, CancelInsert, InsertingaReview As Boolean
    Friend HeldKey As Integer

    'Variables for DataGrid g1 - Reviews
    Friend g1_ButtonCount As Integer
    Friend has_g1_Insert As Boolean = True
    Friend has_g1_Edit As Boolean = True
    Friend has_g1_Delete As Boolean = True
    Friend has_g1_Options As Boolean = True
    Friend has_g1_Custom As Boolean = True
    Friend da_Reviews As New OdbcDataAdapter
    Friend ds_Reviews As New DataSet
    Private Reviews_Connection As New OdbcConnection(strconn)
    Private Reviews_Cmd As OdbcCommand
    Dim Reviews_Trans As OdbcTransaction
    Friend Reviews_TransCommitted As Boolean
    Friend SaveName As String
    Friend ToConclusion, CarryOn As Boolean

    Friend Sub ActionOnReviews_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        ReviewForm = PPSmain.Reviews

        With ReviewForm
            .Visible = False
            origHeight = .Height
            origWidth = .Width
            .origHeight = .ClientSize.Height
            .origWidth = .ClientSize.Width
            .Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            .Width = PPSMainForm.ClientRectangle.Width
            .Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            .Left = 0
            has_g1_Edit = False
            has_g1_Insert = True
            has_g1_Delete = True
            has_g1_Custom = False
            has_g1_Options = True

            ResizeMe2(ReviewForm)

            .Text = "Reviews for " + Trim(openfirst) + Trim(" " + openmiddle) + " " + Trim(openlast)
            .MyBase.btnSpellChkr.Enabled = False

            Load_Reviews_Data()
            .DataGrid1.DataSource = ds_Reviews
            .DataGrid1.DataMember = "Reviews"

            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "Reviews"
            Dim myDataCol1 As New DataGridTextBoxColumn

            ' Copy from green list those fields which will be displayed in the datagrid
            ' 

            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Obj #"
                    .MappingName = "objno"
                    .Width = 0.07 * ReviewForm.DataGrid1.Width '50 '.DataGrid1.Width
                    .NullText = String.Empty
                End With

                'Repeat the following block for each column to be displayed in the datagrid

                'ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                'With .Item(1)                              'Remember to change the Item number!!
                '    .HeaderText = "Objective Title"
                '    .MappingName = "title"
                '    .Width = 0.4 * .DataGrid1.Width  '50 '.DataGrid1.Width
                '    .NullText = String.Empty
                'End With

                ts1.GridColumnStyles.Add(myDataCol1)
                ReviewForm.DataGrid1.TableStyles.Add(ts1)
            End With
            .DataGrid1.CaptionVisible = False


            g1_ButtonCount = 0
            If has_g1_Insert Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            If has_g1_Edit Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            If has_g1_Delete Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            If has_g1_Options Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            If has_g1_Custom Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            .g1_Insert.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Edit.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Delete.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Options.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Custom.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_OK.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Cancel.Top = .DataGrid1.Top + .DataGrid1.Height
            ratio = (100 / g1_ButtonCount) * 0.01
            If has_g1_Insert Then
                .g1_Insert.Width = .DataGrid1.Width * ratio
                .g1_Insert.Left = .DataGrid1.Left
                If has_g1_Edit Then
                    .g1_Edit.Width = .DataGrid1.Width * ratio
                    .g1_Edit.Left = .g1_Insert.Left + .g1_Insert.Width
                    If has_g1_Delete Then
                        .g1_Delete.Width = .DataGrid1.Width * ratio
                        .g1_Delete.Left = .g1_Edit.Left + .g1_Edit.Width
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Delete.Left + .g1_Delete.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Delete.Left + .g1_Delete.Width
                            End If
                        End If
                    Else
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Edit.Left + .g1_Edit.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Edit.Left + .g1_Edit.Width
                            End If
                        End If
                    End If
                Else
                    If has_g1_Delete Then
                        .g1_Delete.Width = .DataGrid1.Width * ratio
                        .g1_Delete.Left = .g1_Insert.Left + .g1_Insert.Width
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Delete.Left + .g1_Delete.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Delete.Left + .g1_Delete.Width
                            End If
                        End If
                    Else
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Insert.Left + .g1_Insert.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Insert.Left + .g1_Insert.Width
                            End If
                        End If
                    End If
                End If
            Else
                If has_g1_Edit Then
                    .g1_Edit.Width = .DataGrid1.Width * ratio
                    .g1_Edit.Left = .DataGrid1.Left
                    If has_g1_Delete Then
                        .g1_Delete.Width = .DataGrid1.Width * ratio
                        .g1_Delete.Left = .g1_Edit.Left + .g1_Edit.Width
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Delete.Left + .g1_Delete.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Delete.Left + .g1_Delete.Width
                            End If
                        End If
                    Else
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Edit.Left + .g1_Edit.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Edit.Left + .g1_Edit.Width
                            End If
                        End If
                    End If
                Else
                    If has_g1_Delete Then
                        .g1_Delete.Width = .DataGrid1.Width * ratio
                        .g1_Delete.Left = .DataGrid1.Left
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Delete.Left + .g1_Delete.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Delete.Left + .g1_Delete.Width
                            End If
                        End If
                    Else
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .DataGrid1.Left
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .DataGrid1.Left
                            End If
                        End If
                    End If
                End If
            End If
            .g1_OK.Width = .DataGrid1.Width * 0.5
            .g1_Cancel.Width = .g1_OK.Width
            .g1_OK.Left = .DataGrid1.Left
            .g1_Cancel.Left = .g1_OK.Left + .g1_OK.Width
            .g1_Insert.Visible = has_g1_Insert
            .g1_Edit.Visible = has_g1_Edit
            .g1_Delete.Visible = has_g1_Delete
            .g1_Options.Visible = has_g1_Options
            .g1_Custom.Visible = has_g1_Custom
            .g1_OK.Visible = False
            .g1_Cancel.Visible = False
            .g1_Insert.Enabled = permitted("Reviews", "Insert")
            .g1_Edit.Enabled = ds_Reviews.Tables(0).Rows.Count > 0 'permitted("Reviews", "Update")
            .g1_Delete.Enabled = permitted("Reviews", "Delete")
            'Reviews_Enabler(False)
            'Add Databindings here


            'If thisform.gsel1.rowcount = 0 And has_g1_Options Then
            '  thisform.gsel1.BOptions.enabled=false
            'End If
            'If reviewtypcount = 0 Then
            '  thisform.label2.visible=false
            'End If

            If ds_Reviews.Tables(0).Rows.Count > 0 Then
                .g1_Delete.Enabled = True
                If "" = ds_Reviews.Tables(0).Rows(0)(7) Then 'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),8]
                    .g1_Delete.Enabled = permitted("Reviews", "Delete")
                Else
                    .g1_Delete.Enabled = UserIsSysAdmin
                End If
            Else
                .g1_Delete.Enabled = False
                .g1_Delete.Enabled = False
            End If
        End With 'ReviewForm

    End Sub 'ActionOnReviews_Load

    Private Sub Load_Reviews_Data()
        Dim tq As String

        If Reviews_TransCommitted Then
            Get_Reviews_Connection()
            Reviews_Trans = Reviews_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
            Reviews_Cmd.Transaction = Reviews_Trans
            Reviews_TransCommitted = False
        End If

        ' 0. mon_begins, 
        ' 1. mon_ending, 
        ' 2. reviewtype, 
        ' 3. revisionmark, 
        ' 4. isnull(rtrim(staff.ffirst)+rtrim(' '+staff.middle)+' '+rtrim(staff.llast),'') as staffname, 
        ' 5. 'yes' as is_signed, 
        ' 6. fullreview, 
        ' 7. reviewsignature, 
        ' 8. '' as reviewbin, 
        ' 9. pointstoponder, 
        '10. pointnowpondering, 
        '11. ponderview, 
        '12. reviews.staff_key, 
        '13. review_key 

        tq = "select mon_begins, mon_ending, reviewtype, revisionmark, isnull(rtrim(staff.ffirst)+rtrim(' '+staff.middle)+' '+rtrim(staff.llast),'') as staffname, 'yes' as is_signed, fullreview, reviewsignature, '' as reviewbin, "
        tq = tq + "pointstoponder, pointnowpondering, ponderview, reviews.staff_key, review_key from reviews left outer join staff on reviews.staff_key = staff.staff_key where reviews.client_key = " + LTrim(Str(openclikey))
        tq = tq + " order by mon_ending desc, notedate desc"
        Try
            Reviews_Cmd.CommandText = tq
            da_Reviews.SelectCommand = Reviews_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_Reviews)
            da_Reviews.Fill(ds_Reviews, "Reviews")
            Try
                da_Reviews.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert command for Reviews", MsgBoxStyle.OkOnly)
            End Try
            Try
                da_Reviews.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create Update Command for Reviews")
                'Dim tq As String
                'tq = "UPDATE ENROLL SET TITLE=?, PROVIDER=?, ENROLL_KEY=? "

                'da_Reviews.UpdateCommand = New OdbcCommand(tq, Reviews_Connection)
                ' 0. TITLE, 
                'da_Reviews.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                'da_Reviews.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                ' 1. PROVIDER, 
                'da_Reviews.UpdateCommand.Parameters.Add("@PROVIDER", OdbcType.Char)
                'da_Reviews.UpdateCommand.Parameters(1).SourceColumn = "PROVIDER"
                ' 2. START, 
                'da_Reviews.UpdateCommand.Parameters.Add("@START", OdbcType.DateTime)
                'da_Reviews.UpdateCommand.Parameters(2).SourceColumn = "START"
                'da_Reviews.UpdateCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                'da_Reviews.UpdateCommand.Parameters(16).SourceColumn = "ENROLL_KEY"
                'da_Reviews.UpdateCommand.Transaction = da_Reviews.InsertCommand.Transaction

            End Try
            Try
                da_Reviews.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Unable to create Delete Command for Reviews")
                'da_Reviews.DeleteCommand = New OdbcCommand("DELETE Reviews WHERE Reviews_KEY = ?", Reviews_Connection)
                'da_Reviews.DeleteCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                'da_Reviews.DeleteCommand.Parameters(0).Value = "SERVOBJ_KEY"
                'da_Reviews.DeleteCommand.Transaction = da_Reviews.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Reviews - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Reviews")
        End Try
        If ds_Reviews.Tables(0).Rows.Count > 0 Then
            Dim z As Integer
            For z = 0 To ds_Reviews.Tables(0).Rows.Count - 1
                If "" = ds_Reviews.Tables(0).Rows(z)(7) Then 'thisform.gsel1.dataray[z,8]
                    ds_Reviews.Tables(0).Rows(z)(5) = "No"
                Else
                    ds_Reviews.Tables(0).Rows(z)(5) = "Yes"
                End If
            Next
        End If
    End Sub
    Private Function Get_Reviews_Connection() As OdbcConnection
        Try
            Reviews_Connection.Open()
            Reviews_Cmd = Reviews_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Reviews table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return Reviews_Connection
    End Function

    Friend Sub ActionOnDataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With ReviewForm
            If "" = ds_Reviews.Tables(0).Rows(Math.Max(0, .DataGrid1.CurrentRowIndex))(7) Then 'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),8]
                .g1_Delete.Enabled = permitted("Reviews", "Delete")
            Else
                .g1_Delete.Enabled = UserIsSysAdmin
            End If
        End With 'ReviewForm

    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Friend Sub ActionOn_g1_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With ReviewForm
            ds_Reviews.Tables(0).Rows(.DataGrid1.CurrentRowIndex).EndEdit()
            da_Reviews.Update(ds_Reviews.Tables(0))
            .g1_Delete.Visible = True
            .g1_Insert.Visible = True
            .g1_Edit.Visible = True
            .g1_Custom.Visible = has_g1_Custom
            .g1_Options.Visible = has_g1_Options
            .g1_OK.Visible = False
            .g1_Cancel.Visible = False
            .g1_Insert.Enabled = permitted("Reviews", "Insert")
            .g1_Edit.Enabled = permitted("Reviews", "Update")
            .g1_Delete.Enabled = permitted("Reviews", "Delete")
            'Reviews_Enabler(False)
            If has_g1_Options Then
                .g1_Options.Enabled = True
            End If
        End With 'ReviewForm

    End Sub 'ActionOn_g1_OK_Click

    Friend Sub ActionOn_g1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim mndd As Date

        With ReviewForm
            .g1_Delete.Visible = False
            .g1_Insert.Visible = False
            .g1_Edit.Visible = False
            .g1_Options.Visible = False
            .g1_Custom.Visible = False
            .g1_OK.Visible = True
            .g1_Cancel.Visible = True
            .DataGrid1.ReadOnly = False
            .DataGrid1.AllowNavigation = True
            .DataGrid1.Enabled = True
            Dim LastRevDate, LastDateofthisType As Date
            Dim LastRevType As String
            If reviewtypcount > 0 Then
                LastRevDate = DateAdd(DateInterval.Day, 30, Now)
                LastRevType = ""
                admit = Now
                Dim z, y As Integer
                For z = 0 To reviewtypcount
                    LastDateofthisType = #1/1/1900#
                    For y = 0 To ds_Reviews.Tables(0).Rows.Count - 1 '1 To This.Parent.rowcount
                        If ds_Reviews.Tables(0).Rows(y)(2).trim = reviewtyps(z) Then 'If Trim(This.Parent.dataray[y,3])==Trim(reviewtypes[z])
                            If ds_Reviews.Tables(0).Rows(y)(1) > LastDateofthisType Then 'If Ctod(This.Parent.dataray[y,2])>lastdateofthistype
                                LastDateofthisType = ds_Reviews.Tables(0).Rows(y)(1) 'Ctod(This.Parent.dataray[y,2])
                            End If
                        End If
                    Next
                    If LastDateofthisType = #1/1/1900# Then
                        Dim LastRevq As String = "select clients.admitted from clients where client_key=" + openclikey.ToString.Trim
                        Dim da_Stuff As New OdbcDataAdapter
                        Dim ds_Stuff As New DataSet
                        Dim Stuff_Connection As New OdbcConnection(strconn)
                        Dim Stuff_Cmd As OdbcCommand
                        Try
                            Stuff_Connection.Open()
                            Stuff_Cmd = Stuff_Connection.CreateCommand
                        Catch ex As Exception
                            MsgBox("Error:  Unable to open connection for Clients table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                        End Try
                        Try
                            Stuff_Cmd.CommandText = LastRevq
                            da_Stuff.SelectCommand = Stuff_Cmd
                            da_Stuff.Fill(ds_Stuff, "clients")
                        Catch ex As Exception
                            MsgBox("Error:  Unable to select Admitted date for client_key= " + openclikey.ToString.Trim + " " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                        End Try
                        If ds_Stuff.Tables("clients").Rows.Count > 0 Then 'If  not oLastRev.Eof Then
                            admit = ds_Stuff.Tables("clients").Rows(0)(0) 'Ttod(oLastRev.Fields("admitted").Value)
                            mndd = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now) 'Date()-Day(Date())
                            mndd = IIf(DateAdd(DateInterval.Day, DatePart(DateInterval.Day, mndd) * -1, mndd) > DateAdd(DateInterval.Day, 1, admit), DateAdd(DateInterval.Day, DatePart(DateInterval.Day, mndd) * -1, mndd), DateAdd(DateInterval.Day, 1, admit)) 'Max(mndd - Day(mndd), admit - 1)
                            If mndd < LastRevDate Then
                                LastRevDate = mndd
                                LastRevType = reviewtyps(z).Trim
                            End If
                        End If
                        Try
                            Stuff_Connection.Close()
                            ds_Stuff.Clear()
                            ds_Stuff.Dispose()
                            da_Stuff.Dispose()
                        Catch ex As Exception
                            MsgBox("Error:  Unable to close connection for Clients table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Close Connection")
                        End Try
                    Else
                        If LastDateofthisType < LastRevDate Then
                            LastRevDate = LastDateofthisType
                            LastRevType = reviewtyps(z).Trim
                        End If
                    End If
                Next
                Dim MonsToGo As Integer
                'if ("yearly"$lastrevtype  or  "annual"$lastrevtype)  and  "semi"$lastrevtype
                If (LastRevType.ToLower.IndexOf("yearly") >= 0 Or LastRevType.ToLower.IndexOf("annual") >= 0) And _
                   LastRevType.ToLower.IndexOf("semi") >= 0 Then
                    MonsToGo = 6
                    'elseif ("yearly"$lastrevtype  or  "annual"$lastrevtype)  and   not  "semi"$lastrevtype
                ElseIf (LastRevType.ToLower.IndexOf("yearly") >= 0 Or LastRevType.ToLower.IndexOf("annual") >= 0) And Not _
                             LastRevType.ToLower.IndexOf("semi") >= 0 Then
                    MonsToGo = 12
                    'elseif "quarterly"$lastrevtype
                ElseIf LastRevType.ToLower.IndexOf("quarterly") >= 0 Then
                    MonsToGo = 3
                Else
                    MonsToGo = 1
                End If
                If LastRevDate < DateAdd(DateInterval.Day, -30, Now) Then 'Date()-30
                    mndd = LastRevDate
                Else
                    mndd = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now) 'Date()-Day(Date())
                    For z = 1 To MonsToGo
                        mndd = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now), mndd) 'mndd - Day(mndd)
                    Next
                    mndd = IIf(mndd > DateAdd(DateInterval.Day, -1, admit), mndd, DateAdd(DateInterval.Day, -1, admit)) 'Max(mndd, admit - 1)
                End If
                .mon_begins = DateAdd(DateInterval.Day, 1, mndd) 'Dtoc(mndd + 1)
                '.mon_ending=Dtoc(Min(Date(),Gomonth(Ctod(reviewform.mon_begins),monstogo)-1))
                .mon_ending = IIf(Now < DateAdd(DateInterval.Day, -1, DateAdd(DateInterval.Month, MonsToGo, .mon_begins)), Now, DateAdd(DateInterval.Day, -1, DateAdd(DateInterval.Month, MonsToGo, .mon_begins)))
                .ReviewType = LastRevType
            Else
                LastDateofthisType = #1/1/1900#
                Dim y As Integer
                For y = 0 To ds_Reviews.Tables(0).Rows.Count - 1 'This.Parent.rowcount
                    If ds_Reviews.Tables(0).Rows(y)(1) > LastDateofthisType Then
                        LastDateofthisType = ds_Reviews.Tables(0).Rows(y)(1)
                    End If
                Next
                If LastDateofthisType = #1/1/1900# Then
                    mndd = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now), Now) 'Date()-Day(Date())
                    mndd = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, mndd), mndd) 'mndd - Day(mndd)
                Else
                    mndd = LastDateofthisType
                End If
                ReviewForm.mon_begins = DateAdd(DateInterval.Day, 1, mndd) 'Dtoc(mndd + 1)
                ReviewForm.mon_ending = IIf(Now < DateAdd(DateInterval.Day, -1, DateAdd(DateInterval.Month, 1, .mon_begins)), Now, DateAdd(DateInterval.Day, -1, DateAdd(DateInterval.Month, 1, .mon_begins))) 'Dtoc(Min(Date(),Gomonth(Ctod(reviewform.mon_begins),1)-1))
                ReviewForm.reviewtype = ""
            End If
            .FullReview = True
            HeldKey = GetaKey("REVIEWS")
            CancelInsert = False
            'Do Form revgets
            Dim RevGetsForm As New PPSmain.RevGets
            RevGetsForm.ShowDialog()
            If Not .CancelInsert Then
                '.deferredupdatecount = .deferredupdatecount + 1
                'Dimension .deferredupdates[.deferredupdatecount]
                '.deferredupdates[.deferredupdatecount]="INSERT REVIEWS (MON_BEGINS, MON_ENDING, PRINTED, CLIENT_KEY, STAFF_KEY, REVIEWTYPE, FULLREVIEW, REVIEW_KEY) VALUES ('"+reviewform.mon_begins+"', '"+reviewform.mon_ending+"', 0, "+Ltrim(Str(openclikey))+", "+Ltrim(Str(userstafky))+", '"+Trim(reviewform.reviewtype)+"', "+Iif(reviewform.fullreview,'1','0')+", "+Ltrim(Str(reviewform.gsel1.heldkey))+")"
                'With .gsel1
                'Declare .dataray[.rowcount+1, alen(.dataray,2)]
                'Ains(.dataray, 1)
                '.rowcount = .rowcount + 1
                '.List.ListIndex = 1
                '.List.Requery()
                '.List.Refresh()
                Try
                    .BindingContext(.ds_Reviews.Tables(0)).EndCurrentEdit()
                    .BindingContext(.ds_Reviews.Tables(0)).Position = .BindingContext(.ds_Reviews.Tables(0)).Count - 1
                    .BindingContext(.ds_Reviews.Tables(0)).AddNew()
                    .BindingContext(.ds_Reviews.Tables(0)).Position = .BindingContext(.ds_Reviews.Tables(0)).Count - 1
                    Dim NewRowDex As Integer = .BindingContext(.ds_Reviews.Tables(0)).Position
                    Dim z As Integer
                    For z = 0 To .ds_Reviews.Tables(0).Columns.Count - 1
                        If .ds_Reviews.Tables(0).Columns(z).DataType.Name = "String" Then
                            .ds_Reviews.Tables(0).Rows(NewRowDex)(z) = ""
                        ElseIf .ds_Reviews.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                               .ds_Reviews.Tables(0).Columns(z).DataType.Name = "Double" Or _
                               .ds_Reviews.Tables(0).Columns(z).DataType.Name = "Single" Then
                            .ds_Reviews.Tables(0).Rows(NewRowDex)(z) = 0
                        ElseIf .ds_Reviews.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                            .ds_Reviews.Tables(0).Rows(NewRowDex)(z) = False
                        ElseIf .ds_Reviews.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                            .ds_Reviews.Tables(0).Rows(NewRowDex)(z) = #1/1/1900#
                        Else
                            MsgBox("Unhandled datatype in Gsel Insert:  " + .ds_Reviews.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to DataGrid1 Insert")
                        End If
                    Next
                    .DataGrid1.CurrentRowIndex = .BindingContext(.ds_Reviews.Tables(0)).Count - 1
                    .DataGrid1.Refresh()
                    ds_Reviews.Tables("Reviews").Rows(.DataGrid1.CurrentRowIndex)(0) = ReviewForm.mon_begins
                    ds_Reviews.Tables("Reviews").Rows(.DataGrid1.CurrentRowIndex)(1) = ReviewForm.mon_ending
                    ds_Reviews.Tables("Reviews").Rows(.DataGrid1.CurrentRowIndex)(2) = ReviewForm.reviewtype
                    ds_Reviews.Tables("Reviews").Rows(.DataGrid1.CurrentRowIndex)(3) = ""
                    ds_Reviews.Tables("Reviews").Rows(.DataGrid1.CurrentRowIndex)(4) = Trim(userfirst) + Trim(" " + usermiddle) + " " + Trim(userlast)
                    ds_Reviews.Tables("Reviews").Rows(.DataGrid1.CurrentRowIndex)(5) = "No"
                    ds_Reviews.Tables("Reviews").Rows(.DataGrid1.CurrentRowIndex)(6) = ReviewForm.fullreview
                    ds_Reviews.Tables("Reviews").Rows(.DataGrid1.CurrentRowIndex)(7) = ""
                    ds_Reviews.Tables("Reviews").Rows(.DataGrid1.CurrentRowIndex)(8) = ""
                    ds_Reviews.Tables("Reviews").Rows(.DataGrid1.CurrentRowIndex)(9) = ""
                    ds_Reviews.Tables("Reviews").Rows(.DataGrid1.CurrentRowIndex)(10) = 0
                    ds_Reviews.Tables("Reviews").Rows(.DataGrid1.CurrentRowIndex)(11) = ""
                    ds_Reviews.Tables("Reviews").Rows(.DataGrid1.CurrentRowIndex)(12) = userstafky
                    '.dataray[1,14]=.heldkey
                    ds_Reviews.Tables("Reviews").Rows(.DataGrid1.CurrentRowIndex)(ds_Reviews.Tables(0).Columns.Count - 1) = HeldKey 'GetaKey("Reviews")
                    'Reviews_Enabler(True)
                Catch ex As Exception

                End Try

                InsertingaReview = True
                '*************Do Form revpicker With 0,true,"Insert"
                .g1_Edit.Enabled = has_g1_Edit
                .g1_Options.Enabled = has_g1_Options
                If "" = ds_Reviews.Tables(0).Rows(.DataGrid1.CurrentRowIndex)(7) Then 'Thisform.gsel1.dataray[thisform.gsel1.list.ListIndex,8]
                    .g1_Delete.Enabled = permitted("Reviews", "Delete")
                Else
                    .g1_Delete.Enabled = UserIsSysAdmin
                End If
                '.List.Refresh()
            Else
                If ds_Reviews.Tables(0).Rows.Count = 0 Then 'Thisform.gsel1.rowcount = 0 Then
                    .g1_Edit.Enabled = False
                    .g1_Delete.Enabled = False
                    .g1_Options.Enabled = False
                End If
            End If
            CancelInsert = False
        End With 'ReviewForm

    End Sub 'ActionOn_g1_Insert_Click

End Class
