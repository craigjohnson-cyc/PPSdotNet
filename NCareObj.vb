Public Class NCareObj

    Friend WithEvents cusBehaviorNCareObj As cusBehaviorNCareObj

    Public Sub New(ByVal pLinkTypeRay() As String, ByVal pDescRay() As String, ByVal pCPSelectedInterv() As Boolean, ByVal pCPObjNo() As String, ByVal pCPObjKey() As Integer, ByVal pSObjNo() As String, ByVal pStartDate As Date, ByVal pEndDate As Date)
        MyBase.new()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call
        cusBehaviorNCareObj = New cusBehaviorNCareObj

        cusBehaviorNCareObj.ActionOnNew(pLinkTypeRay, pDescRay, pCPSelectedInterv, pCPObjNo, pCPObjKey, pSObjNo, pStartDate, pEndDate)

    End Sub

    Private Sub NCareObj_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorNCareObj.ActionOnNCareObj_Load(sender, e)

    End Sub

    Private Sub btnOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnOK.Click

        cusBehaviorNCareObj.ActionOn_btnOK_Click(sender, e)

    End Sub

    Private Sub btnNext_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnNext.Click

        cusBehaviorNCareObj.ActionOn_btnNext_Click(sender, e)

    End Sub

    Private Sub btnPrev_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnPrev.Click

        cusBehaviorNCareObj.ActionOn_btnPrev_Click(sender, e)

    End Sub

    Private Sub Text1_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text1.Validating

        cusBehaviorNCareObj.ActionOnText1_Validating(sender, e)

    End Sub

    Private Sub text2_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text2.Validating

        cusBehaviorNCareObj.ActionOnText2_Validating(sender, e)

    End Sub

    Private Sub text3_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text3.Validating

        cusBehaviorNCareObj.ActionOnText3_Validating(sender, e)
    End Sub

    Private Sub text4_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text4.Validating

        cusBehaviorNCareObj.ActionOnText4_Validating(sender, e)

    End Sub

    Private Sub text5_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text5.Validating

        cusBehaviorNCareObj.ActionOnText5_Validating(sender, e)

    End Sub

    Private Sub text6_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text6.Validating

        cusBehaviorNCareObj.ActionOnText6_Validating(sender, e)

    End Sub

    Private Sub text7_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text7.Validating

        cusBehaviorNCareObj.ActionOnText7_Validating(sender, e)

    End Sub

    Private Sub text8_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text8.Validating

        cusBehaviorNCareObj.ActionOnText8_Validating(sender, e)

    End Sub

    Private Sub text9_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text9.Validating

        cusBehaviorNCareObj.ActionOnText9_Validating(sender, e)

    End Sub

    Private Sub text10_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text10.Validating

        cusBehaviorNCareObj.ActionOnText10_Validating(sender, e)

    End Sub

    Private Sub text11_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text11.Validating

        cusBehaviorNCareObj.ActionOnText11_Validating(sender, e)

    End Sub

    Private Sub text12_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text12.Validating

        cusBehaviorNCareObj.ActionOnText12_Validating(sender, e)

    End Sub

    Private Sub text13_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text13.Validating

        cusBehaviorNCareObj.ActionOnText13_Validating(sender, e)

    End Sub

    Private Sub text14_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text14.Validating

        cusBehaviorNCareObj.ActionOnText14_Validating(sender, e)

    End Sub

    Private Sub text15_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text15.Validating

        cusBehaviorNCareObj.ActionOnText15_Validating(sender, e)

    End Sub

    Private Sub text16_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text16.Validating

        cusBehaviorNCareObj.ActionOnText16_Validating(sender, e)

    End Sub

    Private Sub text17_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text17.Validating

        cusBehaviorNCareObj.ActionOnText17_Validating(sender, e)

    End Sub

    Private Sub text18_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text18.Validating

        cusBehaviorNCareObj.ActionOnText18_Validating(sender, e)

    End Sub

    Private Sub text19_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text19.Validating

        cusBehaviorNCareObj.ActionOnText19_Validating(sender, e)

    End Sub

    Private Sub text20_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles Text20.Validating

        cusBehaviorNCareObj.ActionOnText20_Validating(sender, e)

    End Sub
End Class