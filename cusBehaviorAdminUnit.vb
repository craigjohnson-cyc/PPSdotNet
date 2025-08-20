Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Imports System.Reflection

Public Class cusBehaviorAdminUnit
    Friend origHeight As Integer
    Friend origWidth As Integer
    Friend MouseIsDown = 0

    Friend Sub ActionOnAdminUnit_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        AdminUnitForm = PPSmain.AdminUnit

        With AdminUnitForm
            .Visible = False
            origHeight = .Height
            origWidth = .Width
            .origHeight = .ClientSize.Height
            .origWidth = .ClientSize.Width
            .Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            .Width = PPSMainForm.ClientRectangle.Width
            .Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            .Left = 0
            ResizeMe2(AdminUnitForm)
        End With 'AdminUnitForm

    End Sub

End Class
