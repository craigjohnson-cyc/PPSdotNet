Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Imports System.Reflection
Public Class PPSHelp
    Public origHeight As Integer
    Public origWidth As Integer
    Public MouseIsDown = 0

    Private Sub PPSHelp_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        PPSHelpForm = Me
        Me.Visible = False
        origHeight = Me.Height
        origWidth = Me.Width
        Me.origHeight = Me.ClientSize.Height
        Me.origWidth = Me.ClientSize.Width
        Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
        Width = PPSMainForm.ClientRectangle.Width
        Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
        Left = 0
        ResizeMe2(Me)
        MyBase.btnSpellChkr.Enabled = False
    End Sub
End Class
