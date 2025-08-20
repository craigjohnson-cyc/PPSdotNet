Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorAboutPPS
    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oAboutPPS As cntAboutPPS

    'Data Adapters

    'Data Sets

    'Connections

    'ODBC Commands

    'ODBC Transactions

    'Transaction Flags

    Friend Sub ActionOnAboutPPS_Load(ByRef oCtrl As cntAboutPPS, ByRef oForm As PPSDotNet.Form1)

        oAboutPPS = oCtrl
        oMainForm = oForm

        With oAboutPPS
            .Visible = True

        End With 'oAboutPPS

    End Sub 'ActionOnAboutPPS_Load

    Private Sub LinkLabel1_LinkClicked(ByVal sender As System.Object, ByVal e As System.Windows.Forms.LinkLabelLinkClickedEventArgs) Handles LinkLabel1.LinkClicked
        System.Diagnostics.Process.Start(oAboutPPS.LinkLabel1.Text)
    End Sub
End Class
