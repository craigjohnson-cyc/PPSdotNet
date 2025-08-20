Imports System.ComponentModel
'<ToolboxItem(GetType(HTextBox))> _
Public Class HTextBox
    Implements IComponent



    Private Sub HTextBox_KeyPress(ByVal sender As Object, ByVal e As System.Windows.Forms.KeyPressEventArgs) Handles MyBase.KeyPress
        If e.KeyChar = Microsoft.VisualBasic.ChrW(13) Then
            System.Windows.Forms.SendKeys.Send(Chr(9))
        End If
    End Sub
End Class

