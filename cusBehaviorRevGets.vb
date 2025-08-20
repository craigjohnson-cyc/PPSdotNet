Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorRevGets

    Friend RevGetsForm As Object
    Friend origHeight As Integer
    Friend origWidth As Integer
    Friend MouseIsDown = 0
    Friend ratio As Double
    Friend LastDateOfThisType As Date
    Friend monstogo As Integer

    Friend Sub ActionOnRevGets_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        RevGetsForm = PPSmain.RevGets

        With RevGetsForm
            '.Visible = False
            'origHeight = .Height
            'origWidth = .Width
            '.origHeight = .ClientSize.Height
            '.origWidth = .ClientSize.Width
            '.Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            '.Width = PPSMainForm.ClientRectangle.Width
            '.Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            '.Left = 0

            'ResizeMe2(RevGetsForm)

            If reviewtypcount = 0 Then
                .Label4.Visible = False
                .ComboBox1.Visible = False
            Else
                Dim z As Integer
                For z = 0 To reviewtyps.GetUpperBound(0)
                    .ComboBox1.Items.Add(reviewtyps(z))
                Next
                If .ComboBox1.SelectedIndex > 0 And revprefixcount >= .ComboBox1.SelectedIndex Then
                    ReviewForm.revprefix = reviewprefixes(.ComboBox1.SelectedIndex)
                Else
                    ReviewForm.revprefix = ""
                End If
            End If
        End With 'RevGetsForm

    End Sub 'ActionOnRevGets_Load

    Friend Sub ActionOnComboBox1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With RevGetsForm
            If .ComboBox1.SelectedIndex > 0 And .ComboBox1.SelectedIndex <= reviewprefixes.GetUpperBound(0) Then ' alen(reviewprefixes, 1) Then
                ReviewForm.revprefix = reviewprefixes(.ComboBox1.SelectedIndex)
            Else
                ReviewForm.revprefix = ""
            End If
            LastDateOfThisType = DateAdd(DateInterval.Day, -730, Now) 'date()-730 
            'With ReviewForm.gsel1
            Dim y As Integer
            For y = 0 To ReviewForm.ds_Reviews.Tables(0).Rows.Count - 1 '.rowcount
                If ReviewForm.ds_Reviews.Tables(0).Rows(y)(2).trim = .ComboBox1.SelectedItem.trim Then 'trim(.dataray[y,3])=trim(.ComboBox1.value)
                    If ReviewForm.ds_Reviews.Tables(0).Rows(y)(1) > LastDateOfThisType Then
                        LastDateOfThisType = ReviewForm.ds_Reviews.Tables(0).Rows(y)(1) 'ctod(.dataray[y,2])
                    End If
                End If
            Next
            'endwith()
            'if LastDateOfThisType>date()-730  and  LastDateOfThisType>ctod(reviewform.mon_begins)
            If LastDateOfThisType > DateAdd(DateInterval.Day, -730, Now) And LastDateOfThisType > ReviewForm.mon_begins Then
                'if ("yearly"$.ComboBox1.value .or. "annual"$.ComboBox1.value)  and  "semi"$.ComboBox1.value
                If (.ComboBox1.SelectedItem.tolower.indexof("yearly") >= 0 Or .ComboBox1.SelectedItem.tolower.indexof("annual") >= 0) And _
                .ComboBox1.SelectedItem.tolower.indexof("semi") >= 0 Then
                    monstogo = 6
                    'elseif ("yearly"$.ComboBox1.value .or. "annual"$.ComboBox1.value)  and  .not. "semi"$.ComboBox1.value
                ElseIf (.ComboBox1.SelectedItem.tolower.indexof("yearly") >= 0 Or .ComboBox1.SelectedItem.tolower.indexof("annual") >= 0) And Not _
                .ComboBox1.SelectedItem.tolower.indexof("semi") >= 0 Then
                    monstogo = 12
                ElseIf .ComboBox1.SelectedItem.tolower.indexof("quarterly") >= 0 Then
                    monstogo = 3
                Else
                    monstogo = 1
                End If
                ReviewForm.mon_begins = DateAdd(DateInterval.Day, 1, LastDateOfThisType)
                ReviewForm.mon_ending = IIf(Now < DateAdd(DateInterval.Day, -1, DateAdd(DateInterval.Month, monstogo, ReviewForm.mon_begins)), Now, DateAdd(DateInterval.Day, -1, DateAdd(DateInterval.Month, monstogo, ReviewForm.mon_begins))) 'dtoc(min(date(),gomonth(ctod(reviewform.mon_begins),monstogo)-1))
            End If
        End With 'RevGetsForm

    End Sub 'ActionOnComboBox1_SelectedIndexChanged

    Friend Sub ActionOnDateTimePicker1_ValueChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        ReviewForm.mon_begins = RevGetsForm.DateTimePicker1.Value

    End Sub 'ActionOnDateTimePicker1_ValueChanged

    Friend Sub ActionOnDateTimePicker2_ValueChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        ReviewForm.mon_ending = RevGetsForm.DateTimePicker2.Value

    End Sub 'ActionOnDateTimePicker2_ValueChanged

    Friend Sub ActionOnButton1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        RevGetsForm.Close()

    End Sub 'ActionOnButton1_Click

    Friend Sub ActionOnButton2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        ReviewForm.cancelinsert = True
        RevGetsForm.Close()

    End Sub 'ActionOnButton2_Click
End Class
