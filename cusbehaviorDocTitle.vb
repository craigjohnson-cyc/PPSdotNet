Public Class cusbehaviorDocTitle

    Friend DocTitleForm As Object

    Friend Sub ActionOnDocTitle_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        DocTitleForm = PPSmain.DocTitle
        DocTitleForm.HTextBox1.Text = ReportForm.DocuTitle.Replace(":", "-")
        DocTitleForm.Label2.Text = "Please enter the file name for this " + ReportForm.Rptname.replace("(Word)", "") + " document."

    End Sub 'ActionOnDocTitle_Load

    Friend Sub ActionOnButton1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With DocTitleForm
            ReportForm.DocuTitle = IIf(.HTextBox1.Text.ToLower.Substring(.HTextBox1.Text.Length - 5, 4) = ".doc", _
                                       .HTextBox1.Text.Substring(0, .HTextBox1.Text.Length - 5), _
                                       .HTextBox1.Text.Trim)
            .Close()
        End With 'DocTitleForm

    End Sub 'ActionOnButton1_Click

End Class
