Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorFedRegs

    'Inherits gForm.gFormMW
    Friend origHeight As Integer
    Friend origWidth As Integer
    Friend MouseIsDown = 0

    Friend Sub ActionOnFedRegs_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        FedRegsForm = PPSmain.FedRegs

        With FedRegsForm
            .Visible = False
            origHeight = .Height
            origWidth = .Width
            .origHeight = .ClientSize.Height
            .origWidth = .ClientSize.Width
            .Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            .Width = PPSMainForm.ClientRectangle.Width
            .Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            .Left = 0
            ResizeMe2(FedRegsForm)
        End With 'FedRegsForm

    End Sub 'ActionOnFedRegs_Load


End Class
